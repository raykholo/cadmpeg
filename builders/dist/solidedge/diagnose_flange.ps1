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
    Private Sub CheckFreeInSub(ByVal occurrence As Object, ByVal index As Integer, ByVal name As String, ByVal rot As String, ByVal trans As String)
1612: stepName = "free motion " & name
1613: Dim child As Object = occurrence.SubOccurrences.Item(index)
1614: Dim original(15) As Double
        child.GetMatrix(original)
1616: Dim misses As New List(Of String)()
1617: Dim found As New List(Of String)()
        For k As Integer = 0 To 5
1619: Dim axisName As String = "XYZ".Substring(k Mod 3, 1)
1620: Dim free As Boolean = If(k < 3, trans, rot).Contains(axisName)
1621: Dim kept As Boolean = False
            For Each sign As Double In New Double() {1, -1}
1623: Dim target As Double() = CType(original.Clone(), Double())
1624: If k < 3 Then
                    target(12 + k) += sign * 0.003
                Else
                    ' world turn about axis k-3: each column (local axis image) is rotated
1628: Dim a As Double = sign * 10 * Math.PI / 180, c As Double = Math.Cos(a), s As Double = Math.Sin(a)
1629: Dim i1 As Integer = (k - 3 + 1) Mod 3, i2 As Integer = (k - 3 + 2) Mod 3
                    For col As Integer = 0 To 2
1631: Dim u As Double = original(col * 4 + i1), v As Double = original(col * 4 + i2)
                        target(col * 4 + i1) = c * u - s * v
                        target(col * 4 + i2) = s * u + c * v
                    Next
                End If
                child.PutMatrix(target, True)
1637: Dim now(15) As Double
                occurrence.SubOccurrences.Item(index).GetMatrix(now)
1639: Dim same As Boolean = True
                For i As Integer = 0 To 15
1641: If Math.Abs(now(i) - target(i)) * If(i >= 12, 1000, 1) > 0.0001 Then same = False
                Next
1643: If same Then kept = True
                occurrence.SubOccurrences.Item(index).PutMatrix(original, True)
            Next
            found.Add(If(k < 3, "move ", "turn ") & axisName & If(kept, " free", " locked"))
1647: If kept <> free Then misses.Add(name & ": " & If(k < 3, "move along ", "turn about ") & axisName & " should be " & If(free, "free", "locked") & " but is " & If(kept, "free", "locked"))
        Next
1649: Dim back(15) As Double
        occurrence.SubOccurrences.Item(index).GetMatrix(back)
        For i As Integer = 0 To 15
1652: If Math.Abs(back(i) - original(i)) * If(i >= 12, 1000, 1) > 0.0001 Then
                misses.Add(name & ": did not return to its saved pose after the free-motion check")
                Exit For
            End If
        Next
        LogMessage(currentRecipe & " " & name & ": " & String.Join(", ", found.ToArray()))
1658: If misses.Count > 0 Then Throw Mismatch(String.Join("; ", misses.ToArray()))
    End Sub
    ' Distinct top-level occurrences (part or subassembly name and placement): Occurrences lists pattern copies once or
    ' twice (measured), so a pattern design checks this count instead of Occurrences.Count.
    Private Sub CheckDistinctOccurrences(ByVal doc As Object, ByVal expected As Integer)
1663: Dim seen As New HashSet(Of String)()
        For i As Integer = 1 To CInt(doc.Occurrences.Count)
1665: Dim o As Object = doc.Occurrences.Item(i)
1666: Dim m(15) As Double
            o.GetMatrix(m)
1668: Dim key As String = System.Text.RegularExpressions.Regex.Replace(CStr(o.Name), ":\d+\z", "")
            For Each v As Double In m
                key &= ";" & Math.Round(v, 4).ToString("0.0000", System.Globalization.CultureInfo.InvariantCulture)
            Next
            seen.Add(key)
        Next
1674: If seen.Count <> expected Then Throw Mismatch("assembly has " & CStr(seen.Count) & " distinct occurrences, expected " & CStr(expected))
    End Sub
    Private Sub CollectLeaves(ByVal occurrence As Object, ByVal leaves As List(Of Double()), ByVal seen As HashSet(Of String))
1677: Dim children As Object = Nothing
        Try
            children = occurrence.SubOccurrences
        Catch
        End Try
1682: If children IsNot Nothing AndAlso CInt(children.Count) > 0 Then
            For i As Integer = 1 To CInt(children.Count)
                CollectLeaves(children.Item(i), leaves, seen)
            Next
            Return
        End If
1688: Dim m(15) As Double
        occurrence.GetMatrix(m)
        ' world point = R * local + t; m holds the columns of R (images of the local X, Y, Z axes), then t in metres
1691: Dim leaf As Double() = {m(12) * 1000, m(13) * 1000, m(14) * 1000, m(0), m(4), m(8), m(1), m(5), m(9), m(2), m(6), m(10)}
1692: Dim key As String = ""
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
1705: If seen.Add(key) Then leaves.Add(leaf)
    End Sub
    ' Every leaf part's placement in the top assembly against the answer key: per expected leaf t(3), R(9) row-major and
    ' two flags (check t, check R). Leaves are matched as a set (Solid Edge does not keep the recipe's names).
    Private Sub CheckPlacements(ByVal doc As Object, ByVal expected As Array)
1710: stepName = "placements"
1711: Dim leaves As New List(Of Double())()
1712: Dim seen As New HashSet(Of String)()
        For i As Integer = 1 To CInt(doc.Occurrences.Count)
            CollectLeaves(doc.Occurrences.Item(i), leaves, seen)
        Next
1716: Dim count As Integer = expected.Length \ 14
1717: Dim used(leaves.Count - 1) As Boolean
1718: Dim misses As New List(Of String)()
        ' Leaves with a scored rotation are matched first, so a leaf whose rotation is not scored (a ring or pin at the same
        ' place) cannot take the occurrence another leaf needs.
1721: Dim order As New List(Of Integer)()
        For pass As Integer = 0 To 1
            For e As Integer = 0 To count - 1
1724: If (CDbl(expected.GetValue(e * 14 + 13)) <> 0) = (pass = 0) Then order.Add(e)
            Next
        Next
        For Each e As Integer In order
1728: Dim checkT As Boolean = CDbl(expected.GetValue(e * 14 + 12)) <> 0, checkR As Boolean = CDbl(expected.GetValue(e * 14 + 13)) <> 0
1729: Dim hit As Integer = -1
            For l As Integer = 0 To leaves.Count - 1
1731: If used(l) Then Continue For
1732: Dim ok As Boolean = True
                For j As Integer = 0 To 11
1734: If (j < 3 AndAlso checkT AndAlso Math.Abs(leaves(l)(j) - CDbl(expected.GetValue(e * 14 + j))) > 0.01) OrElse (j >= 3 AndAlso checkR AndAlso Math.Abs(leaves(l)(j) - CDbl(expected.GetValue(e * 14 + j))) > 0.00001) Then ok = False
                Next
1736: If ok Then
                    hit = l
                    Exit For
                End If
            Next
1741: If hit < 0 Then
                misses.Add("no part placed at t=(" & CStr(expected.GetValue(e * 14)) & ", " & CStr(expected.GetValue(e * 14 + 1)) & ", " & CStr(expected.GetValue(e * 14 + 2)) & ")" & If(checkR, " with the expected rotation", ""))
            Else
                used(hit) = True
            End If
        Next
1747: Dim text As New List(Of String)()
        For Each leaf As Double() In leaves
1749: Dim parts As New List(Of String)()
            For Each v As Double In leaf
                parts.Add(Math.Round(v, 4).ToString(System.Globalization.CultureInfo.InvariantCulture))
            Next
            text.Add("[" & String.Join(",", parts.ToArray()) & "]")
        Next
        LogMessage(currentRecipe & " placements: " & String.Join(" ", text.ToArray()))
1756: If leaves.Count <> count Then misses.Add(CStr(leaves.Count) & " part placements, expected " & CStr(count))
1757: If misses.Count > 0 Then Throw Mismatch(String.Join("; ", misses.ToArray()))
    End Sub
    Private Sub SuppressOccurrence(ByVal occurrence As Object, ByVal suppress As Boolean)
1760: Dim variable As Object=If(CBool(occurrence.HasSuppressionVariable()),occurrence.GetSuppressionVariable(),occurrence.AddSuppressionVariable())
        variable.Suppress=suppress
1762: If CBool(variable.Suppress)<>suppress Then Throw New Exception("Occurrence suppression did not persist")
    End Sub
    Private Sub AssemblyState(ByVal doc As Object, ByVal occurrences As Array, ByVal name As String, ByVal active As String, ByVal modelState As Boolean)
1765: BlankProperties(doc)
        doc.Save()
1767: If modelState Then
            stepName="CreateFamilyFile"
            doc.CreateFamilyFile("master",name,False)
1770: Dim members As Object=doc.AssemblyFamilyMembers
            stepName="Family.ActivateMember/second"
            members.ActivateMember(name)
            For Each occurrence As Object In occurrences
                stepName="Family.ExcludeObject"
                members.Item(name).ExcludeObject(occurrence)
            Next
            stepName="Family.ActivateMember/final"
            members.ActivateMember(active)
1779: If CStr(members.ActiveMember)<>active Then Throw New Exception("Assembly member activation did not persist")
        Else
            ' Measured on Solid Edge 2026 (z87, 2026-11-23): Configurations.Apply changes the occurrences' display state only when Solid Edge
            ' has a visible window. Hidden (Application.Visible = False) every occurrence stays Visible = True after Apply, so the view
            ' representation cannot be applied and read back; the recipe is then reported as not scripted, never as built.
1784: If Not CBool(doc.Application.Visible) Then
1785: Dim hidden As New Exception("View representations need a visible Solid Edge window: with Application.Visible = False, Configurations.Apply leaves every occurrence Visible = True (measured on Solid Edge 2026), so the hidden view cannot be applied and read back. Start Solid Edge visibly to build this recipe")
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
1801: If CBool(occurrence.Visible)<>(active="Default") Then Throw New Exception("View representation visibility did not persist")
            Next
        End If
    End Sub

    Private Function MultiFlange(ByVal doc As Object, ByVal model As Object, ByVal payload As String, ByVal thickness As Double, ByVal radius As Double, ByVal neutral As Double) As Object
1807: Dim serializer As New JavaScriptSerializer(),settings As Object=serializer.DeserializeObject(payload)
1808: Dim originalLow(2),originalHigh(2) As Double:model.Body.GetExactRange(originalLow,originalHigh)
1809: If settings.ContainsKey("bend_radius") Then radius=CDbl(settings("bend_radius"))/1000
        For Each selector As Object In settings("edges")
            stepName="multi-edge MultiEdgeFlanges.Add"
1812: Dim geometry As Object=selector("edge"),point As Object=geometry("through")
1813: Dim edge As Object=EdgeAt(model,CDbl(point(0))/1000,CDbl(point(1))/1000,CDbl(point(2))/1000,"XYZ".IndexOf(CStr(geometry("dir"))))
1814: Dim before As Double=BodyVolume(doc),m As Object=System.Reflection.Missing.Value
1815: Dim feature As Object=InvokeMultiEdgeFlange(model.MultiEdgeFlanges,New Object(){1,New Object(){edge},If(CStr(settings("direction"))="+Z",2,1),CDbl(settings("height"))/1000,m,m,ApiConstant("FeaturePropertyConstants","igOutsideDimension"),m,m,m,m,m,m,m,m,CDbl(settings("angle"))*Math.PI/180,134,m,m,m,m,m,m,m,m,m})
            CheckFeature(doc,feature,before,"add","multi flange edge",False)
1817: Dim grownLow(2),grownHigh(2) As Double:model.Body.GetExactRange(grownLow,grownHigh)
1818: Dim z1 As Double=grownLow(2),z2 As Double=grownHigh(2)
1819: If CStr(settings("direction"))="+Z" AndAlso (z2<=originalHigh(2)+0.0000001 OrElse z1<originalLow(2)-0.0000001) Then Throw New Exception("Multi-edge flange direction differs from +Z")
1820: Dim relief As String=If(settings.ContainsKey("bend_relief"),CStr(settings("bend_relief")),"default")
1821: Dim width As Double=-1
1822: If settings.ContainsKey("bend_relief_width") AndAlso Not TypeOf settings("bend_relief_width") Is String Then width=CDbl(settings("bend_relief_width"))/1000
1823: If relief<>"default" OrElse width>=0 Then FlangeRelief(feature,relief,width,-1)
        Next
        stepName="CloseCorners.Add/base thickness edge"
1826: Dim input As Object=EdgeAt(model,originalHigh(0)-radius-thickness,originalHigh(1)-radius-thickness,(originalLow(2)+originalHigh(2))/2,2)
1827: Dim treatment As Integer
        Select Case CStr(settings("corner_relief"))
        Case "round":treatment=5
        Case "square":treatment=8
        Case "tear":treatment=4
        Case Else:Throw New Exception("Unknown corner relief shape")
        End Select
1834: Dim size As Double=CDbl(settings("corner_relief_size"))/1000,gap As Double=CDbl(settings("corner_gap"))/1000
1835: Dim previous As Double=BodyVolume(doc)
1836: Dim corner As Object=ApiType("CloseCorners").GetMethod("Add").Invoke(model.CloseCorners,New Object(){input,1,treatment,size,gap,0.5,0.0,size,Math.PI/4})
1837: If CInt(corner.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Corner relief Status=" & corner.Status)
        CheckFeature(doc,corner,previous,"change","corner relief",False)
1839: If CInt(corner.TreatmentType)<>treatment OrElse Math.Abs(CDbl(corner.CornerGap)-gap)>0.000000001 Then Throw New Exception("Corner relief type/gap differs from recipe")
1840: If treatment=5 AndAlso Math.Abs(CDbl(corner.TreatmentDiameter)-size)>0.000000001 Then Throw New Exception("Corner relief diameter differs from recipe")
1841: If treatment=8 AndAlso Math.Abs(CDbl(corner.SquareSize)-size)>0.000000001 Then Throw New Exception("Square corner relief size differs from recipe")
1842: Return corner
    End Function

    Private Function MakeHem(ByVal doc As Object, ByVal model As Object, ByVal kind As String, ByVal direction As String, ByVal gap As Double, ByVal length As Double, ByVal thickness As Double, ByVal neutral As Double) As Object
        stepName="Hems.Add"
1847: Dim low(2),high(2) As Double:model.Body.GetExactRange(low,high)
1848: Dim y As Double=If(direction="-Y",high(1)-thickness,high(1))
1849: Dim edge As Object=EdgeAt(model,(low(0)+high(0))/2,y,high(2),0)
1850: Dim radius As Double,straight As Double,hemType As Integer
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
1862: Throw New Exception("Unknown hem type " & kind)
        End Select
1864: If radius<=0 OrElse straight<=0 Then Throw New Exception("Invalid hem radius or straight length")
1865: Dim method As System.Reflection.MethodInfo=ApiType("Hems").GetMethod("Add")
1866: Dim args As Object()={edge,hemType,radius,straight,9,11,14,thickness/2,4*thickness,1.5*Math.PI,0.0,thickness,thickness,neutral}
1867: Dim feature As Object=method.Invoke(model.Hems,BindFlangeArguments(method,args))
1868: If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Hem feature Status=" & feature.Status & "; type=" & hemType & ", radius=" & radius & ", straight=" & straight)
1869: Dim afterLow(2),afterHigh(2) As Double:model.Body.GetExactRange(afterLow,afterHigh)
1870: If direction="-Y" AndAlso afterHigh(1)>high(1)+0.0000001 Then Throw New Exception("Hem grew in +Y; expected -Y")
1871: If direction="+Y" AndAlso afterHigh(1)<=high(1)+0.0000001 Then Throw New Exception("Hem did not grow in +Y")
1872: Return feature
    End Function

    Private Function UpperFlangeBounds(ByVal model As Object) As Double()
1876: Dim bodyLow(2),bodyHigh(2) As Double
        model.Body.GetExactRange(bodyLow,bodyHigh)
1878: Dim matches As New List(Of Double())(),faces As Object=model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(faces.Count)
1880: Dim low(2),high(2) As Double
            faces.Item(i).GetRange(low,high)
1882: If Math.Abs(low(1)-bodyHigh(1))<0.0000001 AndAlso Math.Abs(high(1)-bodyHigh(1))<0.0000001 AndAlso high(2)>0.01 AndAlso high(0)-low(0)>0.0000001 Then matches.Add(New Double(){low(0),high(0)})
        Next
1884: If matches.Count<>1 Then Throw New Exception("Partial flange outer face expected one match; measured " & matches.Count)
1885: Return matches(0)
    End Function
    Private Sub PartialFlange(ByVal doc As Object, ByVal model As Object, ByVal firstOffset As Double, ByVal width As Double, ByVal secondOffset As Double)
        stepName="partial flange extent"
        ' The extent was set in the MultiEdgeFlanges.Add call (this edge type has no editable width variables); read it
        ' back from the faces of the body: the flange's outer face must span the requested x range.
1891: Dim low(2),high(2) As Double:model.Body.GetExactRange(low,high)
1892: Dim span As Double=high(0)-low(0)
1893: Dim wantedHigh As Double=If(width>=0,firstOffset+width,span-secondOffset)
1894: Dim actual() As Double=UpperFlangeBounds(model)
1895: If Math.Abs(actual(0)-(low(0)+firstOffset))>0.0000001 OrElse Math.Abs(actual(1)-(low(0)+wantedHigh))>0.0000001 Then Throw New Exception("Partial flange X bounds: measured " & actual(0)*1000 & "," & actual(1)*1000 & "; expected " & (low(0)+firstOffset)*1000 & "," & (low(0)+wantedHigh)*1000 & " mm")
        ' CheckFeature already gated the Status and the volume. Installed 2026 CE sometimes raises E_FAIL when a feature's
        ' Status is read right after the add, so this second read is best effort: the face bounds above are the gate.
1898: Dim healthy As Integer = -1
        For attempt As Integer = 1 To 3
            Try
                healthy = CInt(model.MultiEdgeFlanges.Item(model.MultiEdgeFlanges.Count).Status)
                Exit For
            Catch ex As Exception
                LogMessage("Partial flange Status unreadable (attempt " & CStr(attempt) & "): " & SafeError(ex))
                System.Threading.Thread.Sleep(300)
            End Try
        Next
1908: If healthy <> -1 AndAlso healthy <> CInt(ApiConstant("FeatureStatusConstants","igFeatureOK")) Then Throw New Exception("Partial flange edit left an unhealthy feature")
    End Sub
    Private Sub MakeFlatPattern(ByVal doc As Object, ByVal model As Object)
        stepName="FlatPatternModels.Add"
1912: Dim flat As Object=doc.FlatPatternModels.Add(model)
1913: Dim edge As Object=EdgeAt(model,0.05,0,0,0)
1914: Dim face As Object=FaceAt(model,0.05,0.03,0.002,0,0,1)
1915: Dim method As System.Reflection.MethodInfo=ApiType("FlatPatterns").GetMethod("Add")
        stepName="FlatPatterns.Add"
1917: Dim feature As Object=method.Invoke(flat.FlatPatterns,New Object(){edge,face,edge.StartVertex,0})
1918: If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Flat pattern feature Status=" & feature.Status)
1919: Dim low(2),high(2) As Double
        flat.Body.GetExactRange(low,high)
1921: If (high(0)-low(0))*(high(1)-low(1))*(high(2)-low(2))<=0 Then Throw New Exception("Flat pattern has no solid bounds")
        model.MakeActive()
1923: If Not CBool(model.IsModelActive) Then Throw New Exception("Folded model did not reactivate")
    End Sub

    Private contourNote As String = ""
    Private Function InvokeTyped(ByVal owner As Object, ByVal typeName As String, ByVal member As String, ByVal values As Object()) As Object
1928: Dim method As System.Reflection.MethodInfo = ApiType(typeName).GetMethod(member)
1929: If method Is Nothing Then Throw New Exception("Installed " & typeName & "." & member & " signature missing")
1930: If method.GetParameters().Length <> values.Length Then Throw New Exception(typeName & "." & member & " has " & CStr(method.GetParameters().Length) & " parameters; expected " & CStr(values.Length))
1931: Return method.Invoke(owner, BindFlangeArguments(method, values))
    End Function
    ' Contour flange as the first feature. The L profile is the outer face when the thickness goes to the inside of the
    ' corner and the inner face when it goes to the outside; both cross sections are computed here from the legs, the
    ' bend radius and the thickness, and the measured volume and bounds must equal one of them. Real z87 run
    ' (2026-11-22): thickness inside gave 6171.327 mm3 and bounds x 0..50, z 0..30; outside 6491.327 and z -2..30, x to 52.
    Private Sub CheckContourBase(ByVal doc As Object, ByVal model As Object, ByVal legA As Double, ByVal legB As Double, ByVal width As Double, ByVal thickness As Double, ByVal radius As Double)
        stepName="contour flange geometry"
1939: Dim measured As Double=ExactVolume(model.Body)
1940: Dim bend As Double=(Math.PI/2)*(radius+thickness/2)
1941: Dim inside As Double=width*thickness*((legA-radius-thickness)+(legB-radius-thickness)+bend)
1942: Dim outside As Double=width*thickness*((legA-radius)+(legB-radius)+bend)
1943: Dim low(2),high(2) As Double:model.Body.GetExactRange(low,high)
1944: Dim insideBox As Boolean=Math.Abs(low(2))<0.0000001 AndAlso Math.Abs(high(0)-legA)<0.0000001
1945: Dim outsideBox As Boolean=Math.Abs(low(2)+thickness)<0.0000001 AndAlso Math.Abs(high(0)-legA-thickness)<0.0000001
1946: If insideBox AndAlso Math.Abs(measured-inside)<=inside*0.0001 Then
            contourNote="thickness inside the corner"
        ElseIf outsideBox AndAlso Math.Abs(measured-outside)<=outside*0.0001 Then
            contourNote="thickness outside the corner"
        Else
1951: Throw New Exception("Contour flange volume " & CStr(measured*1000000000.0) & " mm3 matches neither side of the L: inside " & CStr(inside*1000000000.0) & ", outside " & CStr(outside*1000000000.0))
        End If
1953: If Math.Abs(high(1)-low(1)-width)>0.0000001 Then Throw New Exception("Contour flange width " & CStr((high(1)-low(1))*1000) & " mm; expected " & CStr(width*1000))
        LogMessage("Contour flange: " & contourNote)
    End Sub
    ' The flange's bend: the first of its two cylindrical faces (inner and outer). Unbends.Add takes one bend face and
    ' unfolds the whole bend (real run: S11a volume 15390.619, flat y to 76.953).
    Private Function BendFace(ByVal model As Object) As Object
        stepName="bend face lookup"
1960: Dim found As New List(Of Object)()
1961: Dim faces As Object=model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(faces.Count)
1963: Dim face As Object=faces.Item(i)
1964: If IsBendFace(face) Then found.Add(face)
        Next
1966: If found.Count<>2 Then Throw New Exception("Expected the inner and outer bend face of one bend; found " & CStr(found.Count))
1967: Return found(0)
    End Function
    ' The flat face of an unfolded bend zone: a planar face on the top plane (z = thickness) that is narrower than 10 mm along y.
    ' Rebends.Add takes this one face and folds the whole bend back (real run on Solid Edge 2026).
    Private Function FlatBendFace(ByVal model As Object, ByVal thickness As Double) As Object
        stepName="flat bend face lookup"
1973: Dim found As New List(Of Object)()
1974: Dim faces As Object=model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(faces.Count)
1976: Dim face As Object=faces.Item(i)
1977: Dim low(2),high(2) As Double
1978: face.GetRange(low,high)
1979: If high(2)-low(2)<0.0000001 AndAlso Math.Abs(low(2)-thickness)<0.0000001 AndAlso high(1)-low(1)>0.0001 AndAlso high(1)-low(1)<0.01 Then found.Add(face)
        Next
1981: If found.Count=0 Then Throw New Exception("No flat bend face on the unfolded sheet")
1982: Return found(0)
    End Function
    Private Function IsBendFace(ByVal face As Object) As Boolean
1985: Dim low(2),high(2) As Double
1986: face.GetRange(low,high)
1987: Dim spans As Integer=0
        For k As Integer=0 To 2
1989: If high(k)-low(k)>0.0000001 Then spans+=1
        Next
        ' a planar face of this part is flat in one axis; a bend face is curved in two
1992: Dim a1 As Double=high(1)-low(1),a2 As Double=high(2)-low(2),a0 As Double=high(0)-low(0)
1993: Return spans=3 OrElse (spans=2 AndAlso a0>0.0000001 AndAlso a1>0.0000001 AndAlso a2>0.0000001)
    End Function

    Private Function ParametricPlate(ByVal doc As Object, ByVal name As String, ByVal width As Double, ByVal height As Double, ByVal distance As Double, ByVal expression As String) As Object
        stepName="Variables.Add/plate_w"
1998: Dim variable As Object=doc.Variables.Add(name,width.ToString("R",Globalization.CultureInfo.InvariantCulture) & " mm",1)
1999: Dim profile As Object=doc.ProfileSets.Add().Profiles.Add(BasePlane(doc,"XY"))
2000: Dim points As Double(,)={{-width/2000,-height/2000},{width/2000,-height/2000},{width/2000,height/2000},{-width/2000,height/2000}}
2001: Dim lines(3) As Object
        For i As Integer=0 To 3
2003: Dim j As Integer=(i+1) Mod 4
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
2015: Dim dimension As Object=profile.Dimensions.AddLength(lines(0))
        dimension.Value=width/1000
        dimension.Formula=name
2018: If CInt(profile.End(1))<>0 Then Throw New Exception("Parametric rectangle invalid")
2019: Dim profiles As Array=TypedArray("Profile",New Object(){profile})
2020: Dim model As Object=doc.Models.AddFiniteExtrudedProtrusion(1,profiles,PlaneSide(profile.Plane,2,2),distance/1000)
        stepName="depth variable query"
2022: Dim variables As Object=doc.Variables.Query("*")
2023: Dim bound As Integer=0
        For i As Integer=1 To CInt(variables.Count)
2025: Dim candidate As Object=variables.Item(i)
            Try
2027: Dim variableName As String=CStr(doc.Variables.GetName(candidate))
2028: If variableName<>name AndAlso Math.Abs(CDbl(candidate.Value)-distance/1000)<0.000000001 Then
2029: candidate.Formula=expression
2030: If CStr(candidate.Formula).Replace(" ","").ToLowerInvariant()<>expression.Replace(" ","").ToLowerInvariant() Then Throw New Exception("Depth formula did not persist")
                    bound+=1
                End If
            Catch ex As System.MissingMemberException
                ' Query can include non-numeric table rows; those cannot be depth dimensions.
            End Try
        Next
2037: If bound<>1 Then Throw New Exception("Depth expression expected one dimension; bound " & bound)
2038: If Math.Abs(CDbl(variable.Value)-width/1000)>0.000000001 OrElse CStr(dimension.Formula).ToLowerInvariant()<>name.ToLowerInvariant() Then Throw New Exception("Native width parameter binding differs from recipe")
2039: Return model
    End Function

    Private Sub FlangeRelief(ByVal feature As Object, ByVal relief As String, ByVal width As Double, ByVal depth As Double)
2043: If relief<>"default" Then
2044: Dim value As Integer=ApiConstant("FlangeFeatureConstants",If(relief="round","seFlangeBendReliefRound","seFlangeBendReliefSquare"))
            stepName="FlangeRelief/Type"
            feature.BendReliefType=value
2047: If CInt(feature.BendReliefType)<>value Then Throw New Exception("Flange relief type did not persist")
        End If
2049: If width>=0 Then
            stepName="FlangeRelief/UseGlobalWidth"
            feature.UseGlobalBendReliefWidth=False
            stepName="FlangeRelief/Width"
            feature.BendReliefWidth=width
2054: If Math.Abs(CDbl(feature.BendReliefWidth)-width)>0.00000001 Then Throw New Exception("Flange relief width did not persist")
        End If
2056: If depth>=0 Then
            feature.UseGlobalBendReliefDepth=False
            stepName="FlangeRelief/Depth"
            feature.BendReliefDepth=depth
2060: If Math.Abs(CDbl(feature.BendReliefDepth)-depth)>0.00000001 Then Throw New Exception("Flange relief depth did not persist")
        End If
2062: If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Flange relief edit left unhealthy feature Status=" & feature.Status)
    End Sub

    Private Sub ApplyAppearance(ByVal doc As Object, ByVal target As Object, ByVal color As String, ByVal kind As String)
        stepName="FaceStyles.Add"
2067: Dim parent As String = ""
2068: Dim style As Object=Nothing
        Try
            style=doc.FaceStyles.Item("FixtureBuilderSE_" & color)
        Catch ex As Exception
            style=doc.FaceStyles.Add("FixtureBuilderSE_" & color,parent)
        End Try
2074: Dim red As Single = If(color = "red", CSng(1), CSng(0)), blue As Single = If(color = "blue", CSng(1), CSng(0))
2075: Dim green As Single = If(color = "green", CSng(1), CSng(0))
        stepName="FaceStyle.SetDiffuse"
        style.SetDiffuse(red, green, blue)
        stepName="ApplyAppearance/" & kind
2079: If kind = "model" Then
            ApiType("Body").GetProperty("Style").SetValue(target.Body, style, Nothing)
        ElseIf kind = "occurrence" Then
            ApiType("Occurrence").GetProperty("FaceStyle").SetValue(target, style, Nothing)
        Else
            ApiType("Face").GetProperty("Style").SetValue(target, style, Nothing)
        End If
2086: Dim assigned As Object
2087: If kind="model" Then
            assigned=ApiType("Body").GetProperty("Style").GetValue(target.Body,Nothing)
        ElseIf kind="occurrence" Then
            assigned=ApiType("Occurrence").GetProperty("FaceStyle").GetValue(target,Nothing)
        Else
            assigned=ApiType("Face").GetProperty("Style").GetValue(target,Nothing)
        End If
2094: Dim r, g, b As Single
        assigned.GetDiffuse(r,g,b)
2096: If Math.Abs(r-red) > 0.00001 OrElse Math.Abs(g-green) > 0.00001 OrElse Math.Abs(b-blue) > 0.00001 Then Throw New Exception("Appearance did not retain requested RGB")
    End Sub

    Private Function Dependency(ByVal id As String) As String
        Try
2101: Dim filename As String = Path.Combine(RunFolder, id & ".par")
2102: If Not File.Exists(filename) Then Throw New Exception("Missing successful native dependency " & id)
2103: Return filename
        Catch ex As Exception
2105: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Sub ClearInitialRelations(ByVal occurrence As Object)
        Try
        ' Newly inserted occurrence has no user relations; remove automatic ground.
        For i As Integer = occurrence.Relations3d.Count To 1 Step -1
2113: occurrence.Relations3d.Item(i).Delete()
        Next
        Catch ex As Exception
2116: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Function SafeError(ByVal ex As Exception) As String
        While ex.InnerException IsNot Nothing
            ex = ex.InnerException
        End While
2124: Dim message As String = ex.Message
        message = System.Text.RegularExpressions.Regex.Replace(message, "(?i)[A-Z]:\\[^\r\n""<>|]*|\\\\[^\r\n""<>|]+", "<path>")
        message = System.Text.RegularExpressions.Regex.Replace(message, "/(?:[^\s/]+/)+[^\s]*", "<path>")
        For Each value As String In New String() {Environment.UserName, Environment.MachineName}
2128: If value.Length > 0 Then message = System.Text.RegularExpressions.Regex.Replace(message, "(?i)\b" & System.Text.RegularExpressions.Regex.Escape(value) & "\b", "<private>")
        Next
2130: Return message
    End Function

    Private Sub BlankProperties(ByVal doc As Object)
2134: Dim sets As Object = doc.Properties
2135: Dim summary As Object = doc.SummaryInfo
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
2150: If prop Is Nothing Then Continue For
                Try
2152: Dim key As String = CStr(prop.Name).Replace(" ", "").Replace("-", "").ToLowerInvariant()
2153: If New List(Of String)(New String() {"author", "company", "lastauthor", "lastsavedby", "manager", "username", "hardware"}).Contains(key) Then prop.Value = ""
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
2165: Dim low() As Double = {Double.PositiveInfinity, Double.PositiveInfinity, Double.PositiveInfinity}
2166: Dim high() As Double = {Double.NegativeInfinity, Double.NegativeInfinity, Double.NegativeInfinity}
2167: Dim volume As Double = 0, bodies As Integer = 0, faces As Integer = 0, edges As Integer = 0
2168: Dim vertices As New SortedSet(Of String)()
2169: Dim readable As New List(Of Object)()
        For i As Integer = 1 To CInt(doc.Models.Count)
            Try
2172: Dim candidate As Object = doc.Models.Item(i).Body
2173: Dim probe(2), probe2(2) As Double
2174: candidate.GetExactRange(probe, probe2)
                readable.Add(candidate)
            Catch readFailure As System.Runtime.InteropServices.COMException
                LogMessage("model " & CStr(i) & " has no readable body; skipped in the measurement")
            End Try
        Next
        For Each body As Object In readable
2181: Dim a(2), b(2) As Double
            body.GetExactRange(a, b)
            ' Measured on z87: with several bodies the exact physical-properties call reports the whole part for each body,
            ' so each body is read with its own Body.Volume (exact for planar and cylindrical solids) instead.
            volume += If(readable.Count > 1, CDbl(body.Volume), ExactVolume(body)) * 1000000000.0
            bodies += 1
            faces += CInt(body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll")).Count)
            edges += CInt(body.Edges(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll")).Count)
            For j As Integer=1 To CInt(body.Vertices.Count)
2190: Dim point(2) As Double
                body.Vertices.Item(j).GetPointData(point)
                vertices.Add(String.Join(",",Array.ConvertAll(point,Function(v) Math.Round(v*1000,6).ToString("F6",Globalization.CultureInfo.InvariantCulture))))
            Next
            For k As Integer = 0 To 2
                low(k) = Math.Min(low(k), a(k) * 1000.0)
                high(k) = Math.Max(high(k), b(k) * 1000.0)
            Next
        Next
2199: If bodies = 0 OrElse Double.IsNaN(volume) OrElse Double.IsInfinity(volume) OrElse volume <= 0 Then Throw New Exception("Invalid measured solid volume")
        For k As Integer = 0 To 2
2201: If Double.IsNaN(low(k)) OrElse Double.IsInfinity(low(k)) OrElse Double.IsNaN(high(k)) OrElse Double.IsInfinity(high(k)) OrElse low(k) > high(k) Then Throw New Exception("Invalid measured bounds")
        Next
2203: Dim fingerprint As String
        Using hash As System.Security.Cryptography.SHA256=System.Security.Cryptography.SHA256.Create()
            fingerprint=Convert.ToBase64String(hash.ComputeHash(System.Text.Encoding.UTF8.GetBytes(String.Join(";",vertices))))
        End Using
2207: Return New Dictionary(Of String, Object) From {{"vertex_fingerprint",fingerprint},{"volume", volume}, {"bbox", New Object() {low, high}}, {"size", New Double() {high(0)-low(0), high(1)-low(1), high(2)-low(2)}}, {"bodies", bodies}, {"faces", faces}, {"edges", edges}}
    End Function
    Private acceptedMeasurements As New Dictionary(Of String,Dictionary(Of String,Object))()
    Private Sub MeasureSheet(ByVal doc As Object, ByVal measured As Dictionary(Of String,Object))
2211: Dim settings As New Dictionary(Of String,Object)()
        For Each entry As String() In New String()(){New String(){"thickness","seSheetMetalGlobalMaterialThickness"},New String(){"bend_radius","seSheetMetalGlobalBendRadius"},New String(){"k_factor","seSheetMetalGlobalNeutralFactor"}}
2213: Dim value As Object=Nothing
            doc.GetGlobalParameter(ApiConstant("SheetMetalGlobalConstants",entry(1)),value)
            settings(entry(0))=CDbl(value)*If(entry(0)="k_factor",1,1000)
        Next
        measured("solidworks_sheet")=settings
2218: If CInt(doc.FlatPatternModels.Count)>0 Then
2219: Dim low(2),high(2) As Double
            doc.FlatPatternModels.Item(1).Body.GetExactRange(low,high)
2221: Dim sizes() As Double={(high(0)-low(0))*1000,(high(1)-low(1))*1000,(high(2)-low(2))*1000}
            Array.Sort(sizes)
            measured("flat")=New Double(){sizes(2),sizes(1)}
        End If
    End Sub
    Private Sub CompareTwin(ByVal id As String, ByVal measured As Dictionary(Of String,Object), ByVal expected As Object, ByVal misses As List(Of String))
2227: Dim baseId As String=Nothing
2228: If expected.ContainsKey("differs_from") Then baseId=id.Substring(0,id.Length-1) & CStr(expected("differs_from"))
2229: If expected.ContainsKey("manual") AndAlso (id="P05d" OrElse id="P05f") Then baseId=If(id="P05d","P05c","P05e")
2230: If baseId Is Nothing Then Return
2231: If Not acceptedMeasurements.ContainsKey(baseId) Then
            misses.Add("differs_from: measured missing successful " & baseId & ", expected own base measurement")
            Return
        End If
2235: Dim previous As Dictionary(Of String,Object)=acceptedMeasurements(baseId)
2236: Dim same As Boolean=CDbl(previous("faces"))=CDbl(measured("faces")) AndAlso Math.Abs(CDbl(previous("volume"))-CDbl(measured("volume")))<=Math.Abs(CDbl(previous("volume")))*VolumeTolerance
        For i As Integer=0 To 1
            For k As Integer=0 To 2
2239: If Math.Abs(CDbl(previous("bbox")(i)(k))-CDbl(measured("bbox")(i)(k)))>LengthTolerance Then same=False
            Next
        Next
2242: If CStr(previous("vertex_fingerprint"))<>CStr(measured("vertex_fingerprint")) Then same=False
2243: If same Then misses.Add("differs_from " & baseId & ": measured identical volume=" & measured("volume") & ", faces=" & measured("faces") & " and bounds/vertices; expected changed geometry")
    End Sub

    Private Sub CompareNumber(ByVal misses As List(Of String), ByVal label As String, ByVal actual As Object, ByVal expected As Object, ByVal tolerance As Double)
2247: If expected Is Nothing Then Return
2248: Dim a As Double = CDbl(actual), b As Double = CDbl(expected)
2249: If Double.IsNaN(a) OrElse Double.IsInfinity(a) OrElse Math.Abs(a-b) > tolerance Then misses.Add(label & ": measured " & a.ToString("R", Globalization.CultureInfo.InvariantCulture) & ", expected " & b.ToString("R", Globalization.CultureInfo.InvariantCulture))
    End Sub
    Private Function ImportTemplate(ByVal pattern As String) As String
        ' STEP import needs a template; any installed metric template of the right kind works, ANSI Metric preferred.
2253: Dim root As String = Path.Combine(Path.GetDirectoryName(programFolder), "Template")
2254: If Not Directory.Exists(root) Then Return Nothing
2255: Dim found As New List(Of String)(Directory.GetFiles(root, pattern, SearchOption.AllDirectories))
        found.Sort(StringComparer.OrdinalIgnoreCase)
        For Each candidate As String In found
2258: If candidate.IndexOf("ANSI Metric", StringComparison.OrdinalIgnoreCase) >= 0 Then Return candidate
        Next
2260: Return If(found.Count > 0, found(0), Nothing)
    End Function
    Private Function BytesContain(ByVal data As Byte(), ByVal needle As Byte()) As Boolean
        For i As Integer = 0 To data.Length - needle.Length
2264: If data(i) = needle(0) Then
2265: Dim j As Integer = 1
                While j < needle.Length AndAlso data(i + j) = needle(j)
                    j += 1
                End While
2269: If j = needle.Length Then Return True
            End If
        Next
2272: Return False
    End Function
    Private Function StepSolidCount(ByVal stepPath As String) As Integer
2275: Return System.Text.RegularExpressions.Regex.Matches(File.ReadAllText(stepPath), "=\s*MANIFOLD_SOLID_BREP\s*\(").Count
    End Function
    ' Measured on z87 (Solid Edge 2026): the STEP export of a part split into two bodies writes only one of them (E03a holds
    ' 42000 + 18000 mm3; its STEP held one 18000 solid; the Parasolid export holds both; hiding, activating, renaming or
    ' recomputing a body changes nothing). When the STEP holds fewer solids than the part has bodies, every body is exported
    ' on its own (Model.SaveBody to Parasolid, re-entered through the metric part template, saved as STEP by Solid Edge) and
    ' those solids are joined into one shape representation of one STEP file.
    Private Sub CompleteStepBodies(ByVal app As Object, ByVal doc As Object, ByVal id As String, ByVal row As Dictionary(Of String, Object))
        ' The bodies are the models MeasurePart counts: a model whose body has no readable range (the tool body an
        ' intersect consumed, E02d) is not a body of the part.
2285: Dim models As New List(Of Object)()
        For i As Integer = 1 To CInt(doc.Models.Count)
            Try
2288: Dim probe(2), probe2(2) As Double
                doc.Models.Item(i).Body.GetExactRange(probe, probe2)
                models.Add(doc.Models.Item(i))
            Catch unreadable As System.Runtime.InteropServices.COMException
            End Try
        Next
2294: Dim bodies As Integer = models.Count
2295: Dim stepPath As String = Path.Combine(RunFolder, id & ".step")
2296: If bodies <= 1 OrElse StepSolidCount(stepPath) >= bodies Then Return
2297: stepName = "STEP/each body"
2298: Dim written As Integer = StepSolidCount(stepPath)
2299: Dim template As String = ImportTemplate("*metric part.par")
2300: If template Is Nothing Then Throw New Exception("the STEP holds " & CStr(written) & " of " & CStr(bodies) & " bodies, and no installed metric part template can re-enter one body")
2301: Dim pieces As New List(Of String)()
2302: Dim scratch As New List(Of String)()
        Try
            For i As Integer = 1 To bodies
2305: Dim stem As String = Path.Combine(RunFolder, id & "-body" & CStr(i))
                models(i - 1).SaveBody(stem, System.Reflection.Missing.Value, System.Reflection.Missing.Value)
2307: Dim xt As String = stem & ".x_t"
2308: If Not File.Exists(xt) Then xt = stem
2309: If Not File.Exists(xt) Then Throw New Exception("Model.SaveBody wrote no Parasolid file for body " & CStr(i))
                scratch.Add(xt)
                scratch.Add(stem & ".log")
                scratch.Add(stem & ".step")
2313: Dim one As Object = app.Documents.OpenWithTemplate(xt, template, False)
                Try
2315: BlankProperties(one)
                    one.SaveAs(stem & ".step")
                Finally
                    one.Close(False, System.Reflection.Missing.Value, False)
                End Try
2320: If StepSolidCount(stem & ".step") <> 1 Then Throw New Exception("the STEP of body " & CStr(i) & " alone holds " & CStr(StepSolidCount(stem & ".step")) & " solids")
                pieces.Add(File.ReadAllText(stem & ".step"))
            Next
            File.WriteAllText(stepPath, MergeStepSolids(pieces), New System.Text.UTF8Encoding(False))
        Finally
            For Each f As String In scratch
                Try
2327: If File.Exists(f) Then File.Delete(f)
                Catch
                End Try
            Next
        End Try
2332: If StepSolidCount(stepPath) <> bodies Then Throw New Exception("the joined STEP holds " & CStr(StepSolidCount(stepPath)) & " solids, expected " & CStr(bodies))
        row("step_note") = "Solid Edge's STEP export wrote " & CStr(written) & " of the " & CStr(bodies) & " bodies; the STEP joins each body's own Solid Edge STEP"
        LogMessage(id & ": " & CStr(row("step_note")))
    End Sub
    ' Joins the solids of several STEP files written by Solid Edge into the first file: every entity reachable from each
    ' further MANIFOLD_SOLID_BREP is renumbered past the first file's numbers and appended, and the solids are added to the
    ' first file's ADVANCED_BREP_SHAPE_REPRESENTATION. Units and context are the first file's (every piece is a metric part).
    Private Function MergeStepSolids(ByVal texts As List(Of String)) As String
2340: Dim entityPattern As New System.Text.RegularExpressions.Regex("#(\d+)\s*=\s*(.*?);\s*(?=#\d+\s*=|ENDSEC\s*;)", System.Text.RegularExpressions.RegexOptions.Singleline)
2341: Dim refPattern As New System.Text.RegularExpressions.Regex("#(\d+)")
2342: Dim baseText As String = texts(0)
2343: Dim maxId As Integer = 0
        For Each m As System.Text.RegularExpressions.Match In entityPattern.Matches(baseText)
            maxId = Math.Max(maxId, CInt(m.Groups(1).Value))
        Next
2347: Dim added As New System.Text.StringBuilder()
2348: Dim newSolids As New List(Of String)()
        For t As Integer = 1 To texts.Count - 1
2350: Dim entities As New Dictionary(Of Integer, String)()
            For Each m As System.Text.RegularExpressions.Match In entityPattern.Matches(texts(t))
                entities(CInt(m.Groups(1).Value)) = m.Groups(2).Value
            Next
2354: Dim keep As New SortedSet(Of Integer)()
2355: Dim todo As New Stack(Of Integer)()
            For Each kv As KeyValuePair(Of Integer, String) In entities
2357: If System.Text.RegularExpressions.Regex.IsMatch(kv.Value, "^MANIFOLD_SOLID_BREP\s*\(") Then
                    todo.Push(kv.Key)
                    newSolids.Add("#" & CStr(kv.Key + maxId))
                End If
            Next
2362: If todo.Count = 0 Then Throw New Exception("a body's STEP holds no MANIFOLD_SOLID_BREP")
            While todo.Count > 0
2364: Dim n As Integer = todo.Pop()
2365: If keep.Contains(n) Then Continue While
2366: If Not entities.ContainsKey(n) Then Throw New Exception("a body's STEP refers to #" & CStr(n) & ", which it does not define")
                keep.Add(n)
                For Each r As System.Text.RegularExpressions.Match In refPattern.Matches(entities(n))
                    todo.Push(CInt(r.Groups(1).Value))
                Next
            End While
2372: Dim offset As Integer = maxId
            For Each n As Integer In keep
2374: Dim body As String = refPattern.Replace(entities(n), Function(r As System.Text.RegularExpressions.Match) "#" & CStr(CInt(r.Groups(1).Value) + offset))
                added.Append("#" & CStr(n + offset) & "=" & body & ";" & vbLf)
            Next
            For Each kv As KeyValuePair(Of Integer, String) In entities
                maxId = Math.Max(maxId, offset + kv.Key)
            Next
        Next
2381: Dim shape As New System.Text.RegularExpressions.Regex("(=\s*ADVANCED_BREP_SHAPE_REPRESENTATION\s*\(\s*'[^']*'\s*,\s*\()([^)]*)(\))")
2382: If shape.Matches(baseText).Count <> 1 Then Throw New Exception("the first body's STEP has " & CStr(shape.Matches(baseText).Count) & " ADVANCED_BREP_SHAPE_REPRESENTATION entities, expected 1")
2383: Dim merged As String = shape.Replace(baseText, Function(m As System.Text.RegularExpressions.Match) m.Groups(1).Value & m.Groups(2).Value & "," & String.Join(",", newSolids.ToArray()) & m.Groups(3).Value)
2384: Dim dataEnd As Integer = merged.LastIndexOf("ENDSEC;")
2385: If dataEnd < 0 Then Throw New Exception("the first body's STEP has no ENDSEC")
2386: Return merged.Substring(0, dataEnd) & added.ToString() & merged.Substring(dataEnd)
    End Function
    Private Sub Readback(ByVal app As Object, ByVal id As String, ByVal nativeSuffix As String, ByVal row As Dictionary(Of String, Object))
        ' Reopen what was just saved (native, then the STEP translated back in) and compare with the pre-save measurement.
2390: Dim measured As Dictionary(Of String, Object) = CType(row("measured"), Dictionary(Of String, Object))
2391: Dim report As New Dictionary(Of String, Object)()
        For Each suffix As String In New String() {nativeSuffix, ".step"}
2393: Dim doc As Object = Nothing
2394: Dim misses As New List(Of String)()
2395: Dim kind As String = If(suffix = ".step", "STEP", "native")
            Try
2397: stepName = "readback/open " & kind
2398: Dim target As String = Path.Combine(RunFolder, id & suffix)
2399: If suffix <> ".step" AndAlso nativeSuffix <> ".asm" Then
                    ' A saved part or sheet metal file always carries its solid in the PARASOLID storage (stream STREAM0.P_B, stored as UTF-16 names in the
                    ' directory). A file without it opens as an empty part (a loft once saved that way), so it never counts as built.
2402: If Not BytesContain(File.ReadAllBytes(target), System.Text.Encoding.Unicode.GetBytes("STREAM0.P_B")) Then Throw New Exception(id & " saved native file has no solid body stream (PARASOLID/STREAM0.P_B)")
                End If
2404: If suffix = ".step" Then
2405: Dim template As String = ImportTemplate(If(nativeSuffix = ".asm", "*metric assembly.asm", "*metric part.par"))
2406: If template Is Nothing Then
                        report(kind) = "skipped: no installed metric template for STEP import"
                        Continue For
                    End If
2410: doc = app.Documents.OpenWithTemplate(target, template, False)
                Else
2412: doc = app.Documents.Open(target)
                End If
2414: stepName = "readback/measure " & kind
2415: If nativeSuffix = ".asm" Then
                    ' A suppressed or excluded occurrence is not counted by the live session but is stored in the file, so a
                    ' reopened assembly may hold more occurrences, never fewer.
2418: If CInt(doc.Occurrences.Count) < CInt(measured("components")) Then misses.Add(id & " " & kind & " components: measured " & CStr(doc.Occurrences.Count) & ", expected at least " & CStr(measured("components")))
2419: If suffix <> ".step" Then CompareNumber(misses, id & " native relationships", doc.Relations3d.Count, measured("relationships"), 0)
                    report(kind) = New Dictionary(Of String, Object) From {{"components", CInt(doc.Occurrences.Count)}}
                Else
2422: Dim got As Dictionary(Of String, Object) = MeasurePart(doc)
2423: If suffix = ".step" AndAlso CInt(measured("bodies")) > 1 Then
                        ' Measured on z87: Solid Edge re-enters a STEP of several bodies as one body (Import Boolean Solids joins them), so the
                        ' reopened STEP only has to be a solid no bigger than the part; the file itself must hold one solid per body.
2426: Dim solids As Integer = StepSolidCount(target)
2427: If solids <> CInt(measured("bodies")) Then misses.Add(id & " STEP solids: " & CStr(solids) & " in the file, expected " & CStr(measured("bodies")))
2428: If CDbl(got("volume")) <= 0 OrElse CDbl(got("volume")) > CDbl(measured("volume")) * 1.0001 Then misses.Add(id & " STEP volume: measured " & CStr(got("volume")) & ", expected a solid of at most " & CStr(measured("volume")))
                        report(kind) = New Dictionary(Of String, Object) From {{"volume", got("volume")}, {"bbox", got("bbox")}, {"faces", got("faces")}, {"solids", solids}, {"note", "several-body part: the file holds one solid per body; Solid Edge re-enters it as one body, so only a size bound is checked on the reopened STEP"}}
2430: If misses.Count > 0 Then Throw New Exception("saved " & kind & " readback differs: " & String.Join("; ", misses.ToArray()))
                        Continue For
                    End If
                    CompareNumber(misses, id & " " & kind & " volume", got("volume"), measured("volume"), Math.Abs(CDbl(measured("volume"))) * 0.0001)
2434: Dim lowGot As Double() = DirectCast(DirectCast(got("bbox"), Object())(0), Double()), highGot As Double() = DirectCast(DirectCast(got("bbox"), Object())(1), Double())
2435: Dim lowWant As Double() = DirectCast(DirectCast(measured("bbox"), Object())(0), Double()), highWant As Double() = DirectCast(DirectCast(measured("bbox"), Object())(1), Double())
                    For k As Integer = 0 To 2
                        CompareNumber(misses, id & " " & kind & " bbox low[" & CStr(k) & "]", lowGot(k), lowWant(k), 0.01)
                        CompareNumber(misses, id & " " & kind & " bbox high[" & CStr(k) & "]", highGot(k), highWant(k), 0.01)
                    Next
2440: If suffix <> ".step" Then CompareNumber(misses, id & " native faces", got("faces"), measured("faces"), 0)
                    report(kind) = New Dictionary(Of String, Object) From {{"volume", got("volume")}, {"bbox", got("bbox")}, {"faces", got("faces")}}
                End If
            Finally
2444: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
            End Try
2446: If misses.Count > 0 Then Throw New Exception("saved " & kind & " readback differs: " & String.Join("; ", misses.ToArray()))
        Next
        row("readback") = report
    End Sub
    Private Function CompareExpected(ByVal measured As Dictionary(Of String, Object), ByVal expected As Object) As List(Of String)
2451: Dim misses As New List(Of String)()
2452: If expected.ContainsKey("volume") AndAlso expected("volume") IsNot Nothing Then CompareNumber(misses, "volume", measured("volume"), expected("volume"), Math.Abs(CDbl(expected("volume"))) * VolumeTolerance)
2453: If expected.ContainsKey("bbox") AndAlso expected("bbox") IsNot Nothing Then
            For i As Integer = 0 To 1
                For k As Integer = 0 To 2
                    CompareNumber(misses, "bbox[" & i & "][" & k & "]", measured("bbox")(i)(k), expected("bbox")(i)(k), LengthTolerance)
                Next
            Next
        End If
2460: If expected.ContainsKey("size") AndAlso expected("size") IsNot Nothing Then
            For k As Integer = 0 To 2
                CompareNumber(misses, "size[" & k & "]", measured("size")(k), expected("size")(k), LengthTolerance)
            Next
        End If
        For Each key As String In New String() {"bodies", "faces", "edges"}
2466: If expected.ContainsKey(key) Then CompareNumber(misses, key, measured(key), expected(key), 0)
        Next
2468: If expected.ContainsKey("solidworks_sheet") Then
2469: If Not measured.ContainsKey("solidworks_sheet") Then
                misses.Add("sheet settings: measured missing, expected native sheet settings")
            Else
                For Each key As String In New String(){"thickness","bend_radius","k_factor"}
2473: If expected("solidworks_sheet").ContainsKey(key) Then CompareNumber(misses,"sheet." & key,measured("solidworks_sheet")(key),expected("solidworks_sheet")(key),If(key="k_factor",0.00000001,LengthTolerance))
                Next
            End If
        End If
2477: If expected.ContainsKey("flat") AndAlso expected("flat") IsNot Nothing Then
2478: If Not measured.ContainsKey("flat") Then
                misses.Add("flat: measured missing, expected flat dimensions")
            Else
                For k As Integer=0 To 1
                    CompareNumber(misses,"flat[" & k & "]",measured("flat")(k),expected("flat")(k),LengthTolerance)
                Next
            End If
        End If
2486: Return misses
    End Function

    ' ---- Drawings (Draft documents). Everything below is read by the emitter from solidedge_draft.vb. Lengths are metres in the API.
    Private draftDims As New List(Of Object)()

    Private Function DNum(ByVal v As Object) As Double
2493: Return Convert.ToDouble(v, Globalization.CultureInfo.InvariantCulture)
    End Function
    Private Function DDict(ByVal v As Object) As Dictionary(Of String, Object)
2496: Return CType(v, Dictionary(Of String, Object))
    End Function
    Private Function DList(ByVal v As Object) As Object()
2499: If v Is Nothing Then Return New Object() {}
2500: Return CType(v, Object())
    End Function
    Private Function DHas(ByVal d As Dictionary(Of String, Object), ByVal key As String) As Boolean
2503: Return d.ContainsKey(key) AndAlso d(key) IsNot Nothing
    End Function
    Private Function DScale(ByVal text As Object) As Double
2506: If text Is Nothing Then Return 1.0
2507: Dim p As String() = CStr(text).Split(":"c)
2508: Return DNum(p(0)) / DNum(p(1))
    End Function
    Private Function DSheetCode(ByVal size As String, ByVal orientation As String) As Integer
2511: Dim tall As Boolean = orientation.StartsWith("portrait")
2512: If size = "A4" Then Return If(tall, 28, 29)
2513: If size = "A3" Then Return If(tall, 30, 31)
2514: If size = "Letter" Then Return If(tall, 12, 13)
2515: Throw New Exception("Sheet size " & size & " is not mapped")
    End Function
    Private Function DTemplate() As String
2518: Dim p As String = Path.Combine(Path.GetDirectoryName(programFolder), "Template", "ISO Metric", "iso metric draft.dft")
2519: If Not File.Exists(p) Then Throw New Exception("The installed Solid Edge has no ISO Metric draft template")
2520: Return p
    End Function
    Private Sub DBuildPart(ByVal app As Object, ByVal partId As String)
2523: Dim target As String = Path.Combine(RunFolder, partId & ".par")
2524: If File.Exists(target) Then Return
2525: Dim doc As Object = Nothing
        Try
2527: stepName = "draft model " & partId
            currentRecipe = partId
2529: doc = app.Documents.Add("SolidEdge.PartDocument")
2530: doc.ModelingMode = 2
            InitializeInterop(app)
2532: BuildDesign(doc, partId)
2533: BlankProperties(doc)
2534: doc.SaveAs(target)
            ' The STEP copy is the reference a reader's result is compared with, as for every other recipe.
2536: stepName = "draft model STEP " & partId
2537: BlankProperties(doc)
2538: doc.SaveAs(Path.ChangeExtension(target, ".step"))
        Finally
            currentRecipe = ""
2541: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
        End Try
    End Sub
    Private Sub DBuildModel(ByVal app As Object, ByVal model As Dictionary(Of String, Object))
        For Each part As Object In DList(model("parts"))
            DBuildPart(app, CStr(DDict(part)("id")))
        Next
2548: If CStr(model("kind")) <> "assembly" Then Return
2549: Dim target As String = Path.Combine(RunFolder, CStr(model("file")))
2550: If File.Exists(target) Then Return
2551: Dim doc As Object = Nothing
        Try
2553: stepName = "draft assembly " & CStr(model("name"))
2554: doc = app.Documents.Add("SolidEdge.AssemblyDocument")
2555: BlankProperties(doc)
2556: doc.SaveAs(target)
            For Each c As Object In DList(model("components"))
2558: Dim comp As Dictionary(Of String, Object) = DDict(c)
2559: Dim occ As Object = doc.Occurrences.AddByFilename(Dependency(Path.GetFileNameWithoutExtension(CStr(comp("file")))))
                ClearInitialRelations(occ)
2561: Dim at As Object() = DList(comp("at"))
                occ.PutTransform(DNum(at(0)) / 1000, DNum(at(1)) / 1000, DNum(at(2)) / 1000, 0, 0, 0)
2563: If CBool(comp("grounded")) Then doc.Relations3d.AddGround(occ)
            Next
2565: BlankProperties(doc)
2566: doc.SaveAs(target)
2567: stepName = "draft assembly STEP " & CStr(model("name"))
2568: BlankProperties(doc)
2569: doc.SaveAs(Path.ChangeExtension(target, ".step"))
        Finally
2571: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
        End Try
    End Sub
    Private Function DLines(ByVal view As Object) As List(Of Double())
        ' straight edges of a view: x1,y1,x2,y2 in metres in the view's own sheet frame
2576: Dim result As New List(Of Double())()
2577: Dim lines As Object = view.DVLines2d
        For i As Integer = 1 To CInt(lines.Count)
2579: Dim x1, y1, x2, y2 As Double
            lines.Item(i).GetStartPoint(x1, y1)
            lines.Item(i).GetEndPoint(x2, y2)
            result.Add(New Double() {x1, y1, x2, y2})
        Next
2584: Return result
    End Function
    Private Function DLineIndex(ByVal view As Object, ByVal horizontal As Boolean, ByVal length As Double, ByVal pick As String) As Integer
        ' index (1 based) of the horizontal or vertical edge of the wanted length; pick = min/max of the cross coordinate
2588: Dim best As Integer = 0, bestCross As Double = 0
2589: Dim all As List(Of Double()) = DLines(view)
        For i As Integer = 0 To all.Count - 1
2591: Dim l As Double() = all(i)
2592: Dim len As Double = Math.Sqrt((l(2) - l(0)) ^ 2 + (l(3) - l(1)) ^ 2)
2593: Dim isH As Boolean = Math.Abs(l(3) - l(1)) < 0.0000001
2594: Dim isV As Boolean = Math.Abs(l(2) - l(0)) < 0.0000001
2595: If Math.Abs(len - length) > 0.00001 Then Continue For
2596: If horizontal AndAlso Not isH Then Continue For
2597: If Not horizontal AndAlso Not isV Then Continue For
2598: Dim cross As Double = If(horizontal, l(1), l(0))
2599: If best = 0 OrElse (pick = "min" AndAlso cross < bestCross) OrElse (pick = "max" AndAlso cross > bestCross) Then
                best = i + 1
                bestCross = cross
            End If
        Next
2604: If best = 0 Then Throw New Exception("no " & If(horizontal, "horizontal", "vertical") & " edge of length " & CStr(Math.Round(length * 1000, 3)) & " mm in the view")
2605: Return best
    End Function
    Private Function DDump(ByVal view As Object) As String
2608: Dim parts As New List(Of String)()
        For Each l As Double() In DLines(view)
            parts.Add("(" & CStr(Math.Round(l(0) * 1000, 2)) & "," & CStr(Math.Round(l(1) * 1000, 2)) & ")-(" & CStr(Math.Round(l(2) * 1000, 2)) & "," & CStr(Math.Round(l(3) * 1000, 2)) & ")")
        Next
2612: Dim circles As Object = view.DVCircles2d
        For i As Integer = 1 To CInt(circles.Count)
2614: Dim cx, cy As Double
            circles.Item(i).GetCenterPoint(cx, cy)
            parts.Add("circle@" & CStr(Math.Round(cx * 1000, 2)) & "," & CStr(Math.Round(cy * 1000, 2)))
        Next
2618: Return String.Join(" ", parts.ToArray())
    End Function
    Private Function DDimValue(ByVal d As Object) As Double
2621: Return CDbl(d.Value)
    End Function
    Private Sub DMakeHoleCenterline(ByVal sh As Object, ByVal view As Object)
        ' The centerline of a hole seen in section: Centerlines.AddBetweenTwoParallelLines on the two wall edges (the two vertical edges closest to the view centre line).
2625: Dim all As List(Of Double()) = DLines(view)
2626: Dim first As Integer = 0, second As Integer = 0
        For i As Integer = 0 To all.Count - 1
2628: If Math.Abs(all(i)(2) - all(i)(0)) < 0.0000001 AndAlso Math.Abs(all(i)(3) - all(i)(1)) > 0.0000001 Then
2629: If first = 0 OrElse Math.Abs(all(i)(0)) < Math.Abs(all(first - 1)(0)) - 0.0000001 Then
                    second = first
                    first = i + 1
                ElseIf second = 0 OrElse Math.Abs(all(i)(0)) < Math.Abs(all(second - 1)(0)) - 0.0000001 Then
                    second = i + 1
                End If
            End If
        Next
2637: If first = 0 OrElse second = 0 Then Throw New Exception("the section view shows no pair of hole wall edges for a centerline")
        ' Measured on Solid Edge 2026: AddBetweenTwoParallelLines, AddBetweenTwoLines, AddByStart(End) and CenterMarks all raise the TabletPC
        ' inking error and leave the document unsaveable; Add with two points saves and reads back. The line runs along the hole axis (the middle
        ' of the two walls), 2 mm past the walls at both ends, in sheet coordinates (the edge lists are relative to the view origin).
2641: Dim ox, oy As Double
        view.GetOrigin(ox, oy)
2643: Dim axisX As Double = (all(first - 1)(0) + all(second - 1)(0)) / 2
2644: Dim lowY As Double = Math.Min(Math.Min(all(first - 1)(1), all(first - 1)(3)), Math.Min(all(second - 1)(1), all(second - 1)(3)))
2645: Dim highY As Double = Math.Max(Math.Max(all(first - 1)(1), all(first - 1)(3)), Math.Max(all(second - 1)(1), all(second - 1)(3)))
        sh.CenterLines.Add(ox + axisX, oy + lowY - 0.002, 0, ox + axisX, oy + highY + 0.002, 0)
    End Sub
    Private Function DMakeDimension(ByVal sh As Object, ByVal views As List(Of Object), ByVal spec As Dictionary(Of String, Object), ByVal model As String) As Dictionary(Of String, Object)
2649: Dim kind As String = CStr(spec("type"))
2650: stepName = "dimension " & kind & If(DHas(spec, "across"), " across the hole", If(DHas(spec, "between"), " between points", ""))
2651: Dim want As Double = If(DHas(spec, "value"), DNum(spec("value")), 0.0)
2652: Dim view As Object = views(0)
2653: Dim d As Object = Nothing
2654: Dim record As New Dictionary(Of String, Object) From {{"type", kind}, {"want", want}}
2655: If DHas(spec, "view") AndAlso views.Count > 1 Then view = views(views.Count - 1)
2656: If DHas(spec, "across") Then
            ' distance between the two wall edges of the hole in the section view
2658: Dim verticals As New List(Of Integer)()
2659: Dim all As List(Of Double()) = DLines(view)
            For i As Integer = 0 To all.Count - 1
2661: If Math.Abs(all(i)(2) - all(i)(0)) < 0.0000001 AndAlso Math.Abs(Math.Abs(all(i)(3) - all(i)(1)) - 0.01) < 0.00001 AndAlso Math.Abs(all(i)(0)) < want / 1000 * 0.51 Then verticals.Add(i + 1)
            Next
2663: If verticals.Count < 2 Then Throw New Exception("the section view shows " & CStr(verticals.Count) & " hole wall edges, expected 2")
2664: Dim a As Object = view.DVLines2d.Item(verticals(0)), b As Object = view.DVLines2d.Item(verticals(1))
            ' Measured on Solid Edge 2026: with keyPoint False the call reads the whole 10 mm height of the walls, not the gap between them;
            ' with keyPoint True on the lower end point of each wall it reads the gap (5 mm).
2667: Dim xa, ya, xb, yb, xe, ye As Double
            a.GetStartPoint(xa, ya)
            a.GetEndPoint(xe, ye)
2670: If ye < ya Then
                xa = xe
                ya = ye
            End If
            b.GetStartPoint(xb, yb)
            b.GetEndPoint(xe, ye)
2676: If ye < yb Then
                xb = xe
                yb = ye
            End If
            d = sh.Dimensions.AddDistanceBetweenObjects(a, xa, ya, 0, True, b, xb, yb, 0, True)
        ElseIf kind = "radius" Then
            For Each candidate As Object In views
2683: If CInt(candidate.DVCircles2d.Count) > 0 Then view = candidate
            Next
2685: Dim circles As Object = view.DVCircles2d
2686: If CInt(circles.Count) < 1 Then Throw New Exception("the view shows no circle for a radius dimension")
            d = sh.Dimensions.AddRadius(circles.Item(1))
        ElseIf kind = "angle" Then
2689: Dim all As List(Of Double()) = DLines(view)
2690: Dim topIdx As Integer = 0, slopeIdx As Integer = 0
            For i As Integer = 0 To all.Count - 1
2692: Dim l As Double() = all(i)
2693: If Math.Abs(l(3) - l(1)) < 0.0000001 AndAlso (topIdx = 0 OrElse l(1) > all(topIdx - 1)(1)) Then topIdx = i + 1
2694: If Math.Abs(l(3) - l(1)) > 0.0000001 AndAlso Math.Abs(l(2) - l(0)) > 0.0000001 Then slopeIdx = i + 1
            Next
2696: If topIdx = 0 OrElse slopeIdx = 0 Then Throw New Exception("the view has no sloped edge or top edge for an angle")
2697: Dim t As Object = view.DVLines2d.Item(topIdx), s As Object = view.DVLines2d.Item(slopeIdx)
2698: Dim tx, ty, sx, sy As Double
            t.GetStartPoint(tx, ty)
            s.GetEndPoint(sx, sy)
            d = sh.Dimensions.AddAngleBetweenObjects(t, tx, ty, 0, False, s, sx, sy, 0, False)
        ElseIf kind = "aligned" Then
2703: Dim all As List(Of Double()) = DLines(view)
2704: Dim idx As Integer = 0
            For i As Integer = 0 To all.Count - 1
2706: Dim l As Double() = all(i)
2707: If Math.Abs(l(3) - l(1)) > 0.0000001 AndAlso Math.Abs(l(2) - l(0)) > 0.0000001 Then idx = i + 1
            Next
2709: If idx = 0 Then Throw New Exception("the view shows no sloped edge")
            d = sh.Dimensions.AddLength(view.DVLines2d.Item(idx))
        ElseIf DHas(spec, "between") Then
2712: Dim p As Object() = DList(spec("between"))
2713: Dim p0 As Object() = DList(p(0)), p1 As Object() = DList(p(1))
2714: Dim dx As Double = Math.Abs(DNum(p1(0)) - DNum(p0(0))), dy As Double = Math.Abs(DNum(p1(1)) - DNum(p0(1))), dz As Double = Math.Abs(DNum(p1(2)) - DNum(p0(2)))
2715: If model = "D04a" AndAlso Math.Abs(DNum(p0(1)) - 15) < 0.001 AndAlso Math.Abs(DNum(p1(1)) - 15) < 0.001 Then
                For Each candidate As Object In views
2717: If CInt(candidate.DVCircles2d.Count) > 0 Then view = candidate
                Next
                ' hole centre from the back face (x = 0): in the top view, the left edge to the circle centre. Measured on Solid Edge 2026: keyPoint True on both
                ' objects reads the horizontal distance (25); keyPoint False on the edge reads 15 (the distance to the far edge).
2721: Dim circles As Object = view.DVCircles2d
2722: If CInt(circles.Count) < 1 Then Throw New Exception("the view shows no hole circle")
2723: Dim cx, cy As Double
                circles.Item(1).GetCenterPoint(cx, cy)
2725: Dim all As List(Of Double()) = DLines(view)
2726: Dim li As Integer = 0
                For i As Integer = 0 To all.Count - 1
2728: If Math.Abs(all(i)(2) - all(i)(0)) < 0.0000001 AndAlso (li = 0 OrElse all(i)(0) < all(li - 1)(0)) Then li = i + 1
                Next
2730: Dim le As Object = view.DVLines2d.Item(li)
2731: Dim lx, ly As Double
                le.GetStartPoint(lx, ly)
                d = sh.Dimensions.AddDistanceBetweenObjects(le, lx, cy, 0, True, circles.Item(1), cx, cy, 0, True)
            Else
                ' an edge of the model: pick the horizontal / vertical edge of that length, in the view that shows it
2736: Dim horizontal As Boolean = (dx > dz)
2737: Dim length As Double = Math.Max(dx, dz) / 1000
2738: Dim pickView As Object = view
2739: Dim index As Integer = 0
                For Each candidate As Object In views
                    Try
                        index = DLineIndex(candidate, horizontal, length, If(horizontal, "min", If(dz > 0 AndAlso Math.Abs(DNum(p0(0))) < 0.001, "min", "max")))
                        pickView = candidate
                        Exit For
                    Catch
                    End Try
                Next
2748: If index = 0 Then Throw New Exception("no view shows an edge of " & CStr(Math.Max(dx, dz)) & " mm")
                d = sh.Dimensions.AddLength(pickView.DVLines2d.Item(index))
            End If
        Else
            ' linear: width (horizontal) or height (vertical) of the view; without an axis, the bottom horizontal edge of that length
2753: Dim horizontal As Boolean = (Not DHas(spec, "axis")) OrElse (CStr(spec("axis")) = "width")
2754: Dim index As Integer = DLineIndex(view, horizontal, want / 1000, "min")
            d = sh.Dimensions.AddLength(view.DVLines2d.Item(index))
        End If
2757: Dim got As Double = DDimValue(d)
2758: If kind = "angle" Then
            record("got") = got * 180.0 / Math.PI
            record("unit") = "deg"
        Else
            record("got") = got * 1000
            record("unit") = "mm"
        End If
2765: Dim wantCmp As Double = want
2766: If kind = "angle" Then
            ' between the top edge and the sloped edge of the plate: 135 degrees inside the part (45 as the supplement)
2768: Dim g As Double = CDbl(record("got"))
            record("want") = 135.0
2770: If Math.Abs(g - 135.0) > 0.05 AndAlso Math.Abs(g - 45.0) > 0.05 Then Throw New Exception("angle dimension reads " & CStr(Math.Round(g, 4)) & " degrees, expected 135 (or 45)")
        Else
2772: If Math.Abs(CDbl(record("got")) - want) > 0.01 Then Throw New Exception(kind & " dimension reads " & CStr(Math.Round(CDbl(record("got")), 4)) & " mm, expected " & CStr(want) & "; view edges " & DDump(view))
        End If
2774: Return record
    End Function

    Private Sub DDraftRun(ByVal app As Object, ByVal id As String, ByVal data As Dictionary(Of String, Object), ByVal row As Dictionary(Of String, Object))
2778: Dim notes As New List(Of String)()
2779: Dim models As New Dictionary(Of String, Dictionary(Of String, Object))()
        For Each m As Object In DList(data("models"))
2781: Dim md As Dictionary(Of String, Object) = DDict(m)
            models(CStr(md("name"))) = md
            DBuildModel(app, md)
        Next
2785: Dim dft As Object = Nothing
2786: Dim sheetsData As Object() = DList(data("sheets"))
2787: Dim dftPath As String = Path.Combine(RunFolder, id & ".dft")
2788: Dim pdfPath As String = Path.Combine(RunFolder, id & ".pdf")
2789: Dim files As New List(Of String)()
2790: Dim dimRecords As New List(Of Object)()
2791: Dim viewCounts As New List(Of Object)()
2792: Dim extentBefore As String = ""
        Try
2794: stepName = "Documents.Add draft"
            dft = app.Documents.Add("SolidEdge.DraftDocument", DTemplate())
2796: Dim links As New Dictionary(Of String, Object)()
2797: Dim projection As String = ""
            Try
2799: Dim pv As Integer = CInt(dft.FilePreferences.DVProjectionAngle)
                projection = Convert.ToString([Enum].GetName(ApiType("DrawingViewProjectionAngleConstants"), pv)) & "=" & CStr(pv)
            Catch ex As Exception
                projection = "unknown"
            End Try
            notes.Add("projection angle " & projection)
2805: Dim firstAngle As Boolean = projection.ToLowerInvariant().Contains("first")
2806: Dim number As Integer = 0
            For Each s As Object In sheetsData
                number += 1
2809: Dim sd As Dictionary(Of String, Object) = DDict(s)
2810: stepName = "sheet " & CStr(number)
2811: Dim sh As Object
2812: If number = 1 Then
                    sh = dft.ActiveSheet
                Else
                    sh = dft.Sheets.Add("Sheet" & CStr(number), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value)
                    sh.Activate()
                End If
                sh.SheetSetup.SheetSizeOption = DSheetCode(CStr(sd("size")), CStr(sd("orientation")))
2819: Dim w As Double = CDbl(sh.SheetSetup.SheetWidth), h As Double = CDbl(sh.SheetSetup.SheetHeight)
2820: Dim modelName As String = CStr(sd("model"))
2821: Dim model As Dictionary(Of String, Object) = models(modelName)
2822: Dim modelPath As String = Path.Combine(RunFolder, CStr(model("file")))
2823: If Not links.ContainsKey(modelPath) Then links(modelPath) = dft.ModelLinks.Add(modelPath)
2824: Dim ml As Object = links(modelPath)
2825: Dim isAssembly As Boolean = (CStr(model("kind")) = "assembly")
2826: Dim viewObjs As New List(Of Object)()
2827: Dim baseView As Object = Nothing
2828: Dim baseScale As Double = 1.0
2829: Dim bw As Double = 0, bh As Double = 0
2830: Dim bx As Double = 0, by As Double = h * 0.5
                For Each vv As Object In DList(sd("views"))
2832: Dim v As Dictionary(Of String, Object) = DDict(vv)
2833: Dim t As String = CStr(v("type"))
2834: stepName = "sheet " & CStr(number) & " view " & t
2835: Dim scale As Double = If(DHas(v, "scale"), DScale(v("scale")), baseScale)
2836: Dim dv As Object = Nothing
2837: If t = "base" Then
2838: Dim orient As Integer = 4
2839: If DHas(v, "orientation") Then
2840: Dim o As String = CStr(v("orientation"))
2841: If o = "Top" Then orient = 1
2842: If o = "Front" Then orient = 4
                        ElseIf modelName = "D06a" Then
                            orient = 1
                        End If
                        bx = 0.05 + 0.04
2847: If baseView Is Nothing AndAlso viewObjs.Count = 0 Then
                            bx = If(w > 0.25, w * 0.30, w * 0.38)
                        End If
2850: If isAssembly Then
                            dv = sh.DrawingViews.AddAssemblyView(ml, orient, scale, bx, by, 0, "", False, 0)
                        Else
                            dv = sh.DrawingViews.AddPartView(ml, orient, scale, bx, by, 0)
                        End If
2855: If baseView Is Nothing Then
                            baseView = dv
                            baseScale = scale
                        End If
2859: Dim x0, y0, x1, y1 As Double
                        dv.Range(x0, y0, x1, y1)
                        bw = x1 - x0
                        bh = y1 - y0
                    ElseIf t = "projected" Then
2864: If baseView Is Nothing Then Throw New Exception("a projected view needs a base view")
2865: Dim ratio As Double = scale / baseScale
2866: Dim fold As Integer
2867: Dim px As Double, py As Double
2868: Dim dir As String = If(DHas(v, "direction"), CStr(v("direction")), If(CStr(v("orientation")) = "Top", "vertical", If(CStr(v("orientation")) = "Right", "beside", "iso")))
2869: If dir = "iso" Then
                            dv = sh.DrawingViews.AddPartView(ml, 9, scale, w * 0.75, h * 0.62, 0)
                        Else
2872: Dim wantTop As Boolean = (dir = "vertical")
2873: If wantTop Then
                                fold = If(firstAngle AndAlso DHas(v, "orientation"), 2, 1)
                                px = bx
                                py = by + If(fold = 1, 1, -1) * (bh / 2 + Math.Max(bw, bh) * ratio / 2 + 0.02)
                            Else
                                fold = If(firstAngle AndAlso DHas(v, "orientation"), 4, 3)
                                px = bx + If(fold = 3, 1, -1) * (bw / 2 + Math.Max(bw, bh) * ratio / 2 + 0.02)
                                py = by
                            End If
                            dv = sh.DrawingViews.AddByFold(baseView, fold, px, py)
2883: If Math.Abs(ratio - 1.0) > 0.000001 Then
                                dv.ScaleFactor = scale
                            End If
                        End If
                    ElseIf t = "section" Then
2888: Dim cp As Object = baseView.CuttingPlanes.Add()
2889: Dim bx0, by0 As Double
                        baseView.GetOrigin(bx0, by0)
2891: Dim lx As Double = bx0 + DNum(DDict(v("line"))("x")) / 1000 * baseScale
                        cp.Profile.Lines2d.AddBy2Points(lx, by0 - bh / 2 - 0.01, lx, by0 + bh / 2 + 0.01)
                        cp.Caption = "A"
                        dv = cp.CreateView(0)
                        dv.SetOrigin(bx0 + bw / 2 + 0.04 + bw / 2, by0)
                    ElseIf t = "detail" Then
2897: Dim bx0, by0 As Double
                        baseView.GetOrigin(bx0, by0)
2899: Dim radius As Double = DNum(v("diameter")) / 2000 * baseScale
2900: Dim cx As Double = bx0 + bw / 2, cy As Double = by0 + bh / 2
                        dv = sh.DrawingViews.AddDetailView(baseView, cx, cy, radius, scale, bx0 + bw / 2 + 0.05, by0 + bh / 2 + 0.03, False)
                    Else
2903: Throw New Exception("view type " & t)
                    End If
                    viewObjs.Add(dv)
2906: If DHas(v, "labels") AndAlso CBool(v("labels")) Then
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
2921: stepName = "sheet " & CStr(number) & " dimension"
2922: Dim spec As Dictionary(Of String, Object) = DDict(dd)
2923: Dim target As New List(Of Object)()
2924: If DHas(spec, "view") AndAlso viewObjs.Count > 1 Then target.Add(viewObjs(0))
                    target.Add(viewObjs(If(DHas(spec, "view") AndAlso viewObjs.Count > 1, viewObjs.Count - 1, 0)))
2926: If Not DHas(spec, "view") Then
                        target.Clear()
                        For Each vo As Object In viewObjs
                            target.Add(vo)
                        Next
                    End If
                    dimRecords.Add(DMakeDimension(sh, target, spec, modelName))
                Next
                For Each cc As Object In DList(sd("centerlines"))
2935: stepName = "sheet " & CStr(number) & " centerline"
2936: Dim cview As Object = viewObjs(viewObjs.Count - 1)
                    DMakeHoleCenterline(sh, cview)
                Next
2939: If DHas(sd, "note") Then
2940: stepName = "sheet " & CStr(number) & " note"
2941: Dim note As Dictionary(Of String, Object) = DDict(sd("note"))
2942: Dim x0, y0, x1, y1 As Double
                    baseView.Range(x0, y0, x1, y1)
2944: Dim topIdx As Integer = 0
2945: Dim allLines As List(Of Double()) = DLines(baseView)
                    For i As Integer = 0 To allLines.Count - 1
2947: If Math.Abs(allLines(i)(3) - allLines(i)(1)) < 0.0000001 AndAlso (topIdx = 0 OrElse allLines(i)(1) > allLines(topIdx - 1)(1)) Then topIdx = i + 1
                    Next
2949: If topIdx = 0 Then Throw New Exception("the base view has no horizontal top edge")
2950: Dim tl As Object = baseView.DVLines2d.Item(topIdx)
2951: Dim tx, ty As Double
                    tl.GetStartPoint(tx, ty)
                    ' The note: a rectangle balloon whose text is the note and whose leader ends on the top edge. Measured on Solid Edge 2026:
                    ' Leaders.Add leaves the document unsaveable (TabletPC inking error), the rectangle balloon saves, exports to PDF and reads back.
2955: Dim balloonTypes As Type = ApiType("DimBalloonTypeConstants")
2956: Dim calloutType As Object = [Enum].Parse(balloonTypes, "igDimBalloonRectangle")
                    notes.Add("note drawn as a rectangle balloon with a leader to the top edge")
2958: Dim bal As Object = sh.Balloons.AddByTerminator(tl, (x0 + x1) / 2, ty, 0, True)
                    bal.BalloonType = CInt(calloutType)
                    bal.BalloonText = CStr(note("text"))
                    bal.SetFreeSpacePoint(x1 + 0.03, y1 + 0.02, 0)
                End If
2963: If DHas(sd, "parts_list") Then
2964: stepName = "sheet " & CStr(number) & " parts list"
2965: Dim pls As Object = Nothing
2966: Dim last As String = ""
                    For Each holder As Object In New Object() {dft, sh, baseView}
                        Try
                            pls = holder.PartsLists
2970: If pls IsNot Nothing Then Exit For
                        Catch ex As Exception
                            last = ex.Message
                        End Try
                    Next
2975: If pls Is Nothing Then Throw New Exception("no PartsLists collection on the draft document, sheet or view: " & last)
2976: Dim balloons As Integer = If(DList(sd("balloons")).Length > 0, 1, 0)
2977: Dim pl As Object = pls.Add(baseView, "", balloons, 1)
                    pl.SetOrigin(w - 0.12, h - 0.03)
                    pl.Update()
                End If
            Next
2982: If DHas(data, "edit") Then
2983: stepName = "edit the part and update the drawing"
2984: Dim edit As Dictionary(Of String, Object) = DDict(data("edit"))
2985: Dim v1 As Object = dft.Sheets.Item(1).DrawingViews.Item(1)
2986: Dim a0, b0, a1, b1 As Double
                v1.Range(a0, b0, a1, b1)
                extentBefore = CStr(Math.Round((a1 - a0) * 1000, 3)) & " x " & CStr(Math.Round((b1 - b0) * 1000, 3))
2989: Dim partFile As String = Path.Combine(RunFolder, CStr(DDict(DList(data("models"))(0))("file")))
2990: Dim partDoc As Object = app.Documents.Open(partFile)
                Try
2992: Dim ext As Object = partDoc.Models.Item(1).ExtrudedProtrusions.Item(1)
                    Try
                        ext.Depth = DNum(edit("distance")) / 1000
                    Catch ex As Exception
2996: Dim names As New List(Of String)()
                        For Each mi As System.Reflection.MemberInfo In ApiType("ExtrudedProtrusion").GetMembers()
2998: If System.Text.RegularExpressions.Regex.IsMatch(mi.Name, "Depth|Length|Distance|Extent|Dimension|Offset") Then names.Add(mi.Name)
                        Next
3000: Throw New Exception("ExtrudedProtrusion length not settable (" & ex.Message & "); members: " & String.Join(" ", names.ToArray()))
                    End Try
3002: BlankProperties(partDoc)
                    partDoc.Save()
                    ' The part's STEP copy follows the edit, so it stays the reference for the saved part.
3005: BlankProperties(partDoc)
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
3018: Dim extentAfter As String = CStr(Math.Round((a1 - a0) * 1000, 3)) & " x " & CStr(Math.Round((b1 - b0) * 1000, 3))
                notes.Add("view extent before the part edit " & extentBefore & " mm, after " & extentAfter & " mm")
3020: If extentBefore = extentAfter Then Throw New Exception("the drawing view did not change when its part was edited (" & extentBefore & " mm)")
            End If
            ' title block fields: the recipe's own values; author and company are the fixed builder identity
3023: stepName = "title block"
3024: BlankProperties(dft)
            dft.SummaryInfo.Author = "Fixture Builder"
            dft.SummaryInfo.Company = "Fixture Builder"
3027: Dim tb2 As Object = data("title_block")
3028: If TypeOf tb2 Is Dictionary(Of String, Object) Then
3029: Dim t2 As Dictionary(Of String, Object) = DDict(tb2)
3030: If DHas(t2, "title") Then dft.SummaryInfo.Title = CStr(t2("title"))
3031: If DHas(t2, "part_number") Then dft.SummaryInfo.DocumentNumber = CStr(t2("part_number"))
3032: If DHas(t2, "designer") Then dft.SummaryInfo.Manager = CStr(t2("designer"))
            End If
3034: stepName = "SaveAs draft"
            dft.SaveAs(dftPath)
            files.Add(id & ".dft")
3037: stepName = "SaveAs PDF"
            dft.SaveAs(pdfPath)
            files.Add(id & ".pdf")
3040: If DHas(data, "export") Then
3041: stepName = "export DXF"
                files.AddRange(DExportDxf(dft, id, sheetsData.Length))
            End If
        Finally
3045: If dft IsNot Nothing Then dft.Close(False, System.Reflection.Missing.Value, False)
        End Try
3047: stepName = "draft readback"
3048: Dim problems As List(Of String) = DReadback(app, id, dftPath, data, dimRecords, notes, pdfPath)
3049: Dim pdfInfo As New FileInfo(pdfPath)
3050: If Not pdfInfo.Exists OrElse pdfInfo.Length < 600 Then problems.Add("the exported PDF is empty (" & CStr(If(pdfInfo.Exists, pdfInfo.Length, -1)) & " bytes)")
        row("measured") = New Dictionary(Of String, Object) From {{"sheets", sheetsData.Length}, {"views", viewCounts.ToArray()}, {"dimensions", dimRecords.ToArray()}, {"pdf_bytes", pdfInfo.Length}}
        row("observations") = notes.ToArray()
3053: If problems.Count > 0 Then
            row("status") = "fail"
            row("mismatches") = problems
3056: Throw New Exception(String.Join("; ", problems.ToArray()))
        End If
        For Each m As Object In DList(data("models"))
3059: Dim md As Dictionary(Of String, Object) = DDict(m)
            For Each part As Object In DList(md("parts"))
                files.Add(CStr(DDict(part)("id")) & ".par")
3062: If File.Exists(Path.Combine(RunFolder, CStr(DDict(part)("id")) & ".step")) Then files.Add(CStr(DDict(part)("id")) & ".step")
            Next
3064: If CStr(md("kind")) = "assembly" Then
                files.Add(CStr(md("file")))
3066: If File.Exists(Path.Combine(RunFolder, Path.ChangeExtension(CStr(md("file")), ".step"))) Then files.Add(Path.ChangeExtension(CStr(md("file")), ".step"))
            End If
        Next
        row("files") = files.ToArray()
    End Sub
    Private Function DExportDxf(ByVal dft As Object, ByVal id As String, ByVal sheetCount As Integer) As List(Of String)
3072: Dim made As New List(Of String)()
3073: If sheetCount <= 1 Then
            dft.SaveCopyAs(Path.Combine(RunFolder, id & ".dxf"))
            made.Add(id & ".dxf")
        Else
3077: Dim folder As String = Path.Combine(RunFolder, id & "-dxf")
            Directory.CreateDirectory(folder)
            For n As Integer = 1 To sheetCount
                dft.Sheets.Item(n).Activate()
                dft.SaveCopyAs(Path.Combine(folder, id & "-sheet" & CStr(n) & ".dxf"))
            Next
3083: Dim asm As System.Reflection.Assembly = System.Reflection.Assembly.Load("System.IO.Compression.FileSystem, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b77a5c561934e089")
3084: Dim zipType As Type = asm.GetType("System.IO.Compression.ZipFile")
            zipType.GetMethod("CreateFromDirectory", New Type() {GetType(String), GetType(String)}).Invoke(Nothing, New Object() {folder, Path.Combine(RunFolder, id & ".zip")})
            made.Add(id & ".zip")
        End If
        For Each f As String In made
3089: If New FileInfo(Path.Combine(RunFolder, f)).Length = 0 Then Throw New Exception("export " & f & " is empty")
        Next
3091: Return made
    End Function
    Private Function DReadback(ByVal app As Object, ByVal id As String, ByVal path As String, ByVal data As Dictionary(Of String, Object), ByVal dimRecords As List(Of Object), ByVal notes As List(Of String), ByVal pdfPath As String) As List(Of String)
3094: Dim problems As New List(Of String)()
3095: Dim doc As Object = Nothing
        Try
3097: doc = app.Documents.Open(path)
3098: Dim sheetsData As Object() = DList(data("sheets"))
3099: Dim sheetCount As Integer = CInt(doc.Sheets.Count)
3100: Dim workSheets As New List(Of Object)()
            For i As Integer = 1 To sheetCount
3102: Dim sh As Object = doc.Sheets.Item(i)
3103: If CInt(sh.SectionType) = 0 Then workSheets.Add(sh)
            Next
3105: If workSheets.Count <> sheetsData.Length Then problems.Add("sheets: read back " & CStr(workSheets.Count) & ", expected " & CStr(sheetsData.Length))
3106: Dim dimsTotal As Integer = 0
            For i As Integer = 0 To Math.Min(workSheets.Count, sheetsData.Length) - 1
3108: Dim sh As Object = workSheets(i)
3109: Dim sd As Dictionary(Of String, Object) = DDict(sheetsData(i))
3110: Dim expectViews As Integer = DList(sd("views")).Length
3111: Dim gotViews As Integer = CInt(sh.DrawingViews.Count)
3112: If gotViews <> expectViews Then problems.Add("sheet " & CStr(i + 1) & " views: read back " & CStr(gotViews) & ", expected " & CStr(expectViews))
3113: Dim code As Integer = DSheetCode(CStr(sd("size")), CStr(sd("orientation")))
3114: If CInt(sh.SheetSetup.SheetSizeOption) <> code Then problems.Add("sheet " & CStr(i + 1) & " size code: read back " & CStr(sh.SheetSetup.SheetSizeOption) & ", expected " & CStr(code))
3115: Dim types As New List(Of String)()
                For k As Integer = 1 To gotViews
3117: Dim vw As Object = sh.DrawingViews.Item(k)
3118: Dim cap As String = ""
3119: If CInt(vw.DrawingViewType) = 4 Then
                        Try
                            cap = " caption " & CStr(vw.CaptionDisplayedTextPrimary)
                        Catch ex As Exception
                        End Try
                    End If
                    types.Add(CStr(CInt(vw.DrawingViewType)) & "@" & CStr(Math.Round(CDbl(vw.ScaleFactor), 4)) & cap)
                Next
                notes.Add("sheet " & CStr(i + 1) & " " & CStr(sd("size")) & " " & CStr(sd("orientation")) & " " & CStr(Math.Round(CDbl(sh.SheetSetup.SheetWidth) * 1000, 1)) & "x" & CStr(Math.Round(CDbl(sh.SheetSetup.SheetHeight) * 1000, 1)) & " mm, view type@scale: " & String.Join(", ", types.ToArray()))
3128: Dim expectScales As New List(Of Double)()
3129: Dim baseScale As Double = 1.0
                For Each vv As Object In DList(sd("views"))
3131: Dim v As Dictionary(Of String, Object) = DDict(vv)
3132: If DHas(v, "scale") Then
                        expectScales.Add(DScale(v("scale")))
3134: If CStr(v("type")) = "base" Then baseScale = DScale(v("scale"))
                    ElseIf CStr(v("type")) = "projected" OrElse CStr(v("type")) = "section" Then
                        expectScales.Add(baseScale)
                    End If
                Next
3139: Dim expectCenterlines As Integer = DList(sd("centerlines")).Length
3140: If expectCenterlines > 0 AndAlso CInt(sh.CenterLines.Count) <> expectCenterlines Then problems.Add("sheet " & CStr(i + 1) & " centerlines: read back " & CStr(sh.CenterLines.Count) & ", expected " & CStr(expectCenterlines))
3141: Dim gotDims As Integer = CInt(sh.Dimensions.Count)
                dimsTotal += gotDims
3143: Dim expectDims As Integer = DList(sd("dimensions")).Length
3144: If gotDims <> expectDims Then problems.Add("sheet " & CStr(i + 1) & " dimensions: read back " & CStr(gotDims) & ", expected " & CStr(expectDims))
3145: If DHas(sd, "note") Then
3146: Dim found As Boolean = False
                    For k As Integer = 1 To CInt(sh.Balloons.Count)
3148: If CStr(sh.Balloons.Item(k).BalloonText).Contains(CStr(DDict(sd("note"))("text"))) Then found = True
                    Next
3150: If Not found Then problems.Add("note text " & CStr(DDict(sd("note"))("text")) & " not found on the reopened sheet")
                End If
3152: If DHas(sd, "parts_list") Then
3153: Dim plc As Integer = 0
                    For Each holder As Object In New Object() {doc, sh}
                        Try
                            plc = Math.Max(plc, CInt(holder.PartsLists.Count))
                        Catch ex As Exception
                        End Try
                    Next
3160: If plc < 1 Then problems.Add("parts list missing after reopen")
3161: Dim expectBalloons As Integer = DList(sd("balloons")).Length
3162: If expectBalloons > 0 Then
3163: Dim bc As Integer = CInt(sh.Balloons.Count)
3164: If bc < expectBalloons Then problems.Add("balloons: read back " & CStr(bc) & ", expected " & CStr(expectBalloons))
                    End If
                End If
                ' dimension values as stored
3168: Dim stored As New List(Of String)()
                For k As Integer = 1 To gotDims
3170: Dim dm As Object = sh.Dimensions.Item(k)
                    stored.Add(CStr(Math.Round(CDbl(dm.Value) * 1000, 4)))
                Next
                notes.Add("sheet " & CStr(i + 1) & " dimension values as stored (m x 1000; an angle is in radians x 1000): " & String.Join(", ", stored.ToArray()))
3174: Dim recorded As Integer = 0
                For Each rec As Object In dimRecords
                    recorded += 1
                Next
            Next
3179: Dim tbd As Object = data("title_block")
3180: If TypeOf tbd Is Dictionary(Of String, Object) Then
3181: Dim t2 As Dictionary(Of String, Object) = DDict(tbd)
3182: If DHas(t2, "title") AndAlso CStr(doc.SummaryInfo.Title) <> CStr(t2("title")) Then problems.Add("title: read back " & CStr(doc.SummaryInfo.Title) & ", expected " & CStr(t2("title")))
3183: If DHas(t2, "part_number") AndAlso CStr(doc.SummaryInfo.DocumentNumber) <> CStr(t2("part_number")) Then problems.Add("part number: read back " & CStr(doc.SummaryInfo.DocumentNumber) & ", expected " & CStr(t2("part_number")))
3184: If DHas(t2, "designer") AndAlso CStr(doc.SummaryInfo.Manager) <> CStr(t2("designer")) Then problems.Add("designer: read back " & CStr(doc.SummaryInfo.Manager) & ", expected " & CStr(t2("designer")))
            End If
            notes.Add("author/company read back: " & CStr(doc.SummaryInfo.Author) & " / " & CStr(doc.SummaryInfo.Company))
3187: If DHas(data, "edit") Then
                ' Measured on Solid Edge 2026: a PDF saved from the drawing in the session that updated it after a part edit is 16 bytes;
                ' the same export from the reopened drawing is the full page.
                doc.UpdateAll(True)
3191: doc.SaveAs(pdfPath)
            End If
        Finally
3194: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
        End Try
3196: Return problems
    End Function

    Public Sub Run(ByVal output As String, ByVal payload As String)
3200: Dim app As Object = System.Runtime.InteropServices.Marshal.GetActiveObject("SolidEdge.Application")
3201: Dim oldAlerts As Boolean = CBool(app.DisplayAlerts)
3202: Dim serializer As New JavaScriptSerializer()
        serializer.MaxJsonLength = Integer.MaxValue
3204: Dim rows As New List(Of Object)()
        acceptedMeasurements.Clear()
        Try
            app.DisplayAlerts = False
3208: Dim version As String = CStr(app.Version)
3209: Dim parts As String() = version.Split("."c)
3210: If parts.Length <> 4 Then Throw New Exception("Expected Solid Edge aa.bb.cc.dd version")
3211: Dim build As String = parts(2) & "." & parts(3)
            ' Never reuse, empty or overwrite an existing folder: take the first free build_solidedge-<version>[-n].
3213: Dim stem As String = "build_solidedge-SolidEdge-" & BuilderVersion
3214: Dim attempt As Integer = 1
            Do
                RunFolder = Path.Combine(output, If(attempt = 1, stem, stem & "-" & CStr(attempt)))
3217: If Not Directory.Exists(RunFolder) AndAlso Not File.Exists(RunFolder) AndAlso Not File.Exists(RunFolder & ".zip") Then Exit Do
                attempt += 1
            Loop
            Directory.CreateDirectory(RunFolder)
            RunFolder = Path.GetFullPath(RunFolder)
            LogMessage("Output folder: " & RunFolder)
            For Each design As Object In CType(serializer.DeserializeObject(payload), Object())
3224: Dim id As String = CStr(design("id"))
                currentRecipe=id
                cardNotes.Clear()
3227: Dim row As New Dictionary(Of String, Object) From {{"id", id}, {"app", "SolidEdge"}, {"version", version}, {"build", build}, {"output", System.IO.Path.GetFileName(RunFolder)}, {"status", "not_scripted"}, {"error", CStr(design("why_not"))}, {"files", New String() {}}, {"seconds", 0.0}}
3228: Dim nativeSuffix As String = CStr(design("suffix"))
3229: Dim clock As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
3230: Dim doc As Object = Nothing
                Try
3232: If CBool(design("scripted")) AndAlso design.ContainsKey("draft") Then
                        DDraftRun(app, id, CType(design("draft"), Dictionary(Of String, Object)), row)
                        row("status") = "ok"
                        row("error") = ""
                    ElseIf CBool(design("scripted")) Then
3237: stepName = "Documents.Add"
3238: doc = app.Documents.Add(CStr(design("progid")))
3239: stepName = "ModelingMode"
3240: If CStr(design("suffix")) <> ".asm" Then doc.ModelingMode = 2
3241: stepName = "runtime interop"
                        InitializeInterop(app)
3243: If nativeSuffix=".asm" Then
                            stepName="privacy/initial assembly save"
3245: BlankProperties(doc)
3246: doc.SaveAs(Path.Combine(RunFolder,id & nativeSuffix))
                        End If
3248: BuildDesign(doc, id)
3249: If nativeSuffix=".asm" Then row("measured")=New Dictionary(Of String,Object) From {{"components",CInt(doc.Occurrences.Count)},{"relationships",CInt(doc.Relations3d.Count)},{"joints",jointRecords.ToArray()}}
3250: If cardNotes.Count>0 Then row("notes")=cardNotes.ToArray()
3251: stepName = "measure/expect"
3252: If nativeSuffix <> ".asm" Then
3253: Dim measured As Dictionary(Of String, Object) = MeasurePart(doc)
3254: If nativeSuffix=".psm" Then MeasureSheet(doc,measured)
                            row("measured") = measured
3256: Dim misses As List(Of String) = CompareExpected(measured, design("expect"))
                            CompareTwin(id,measured,design("expect"),misses)
                            row("mismatches") = misses
3259: If misses.Count > 0 Then
                                row("status") = "fail"
3261: Throw New Exception(String.Join("; ", misses.ToArray()))
                            End If
                        End If
3264: stepName = "privacy/native"
3265: BlankProperties(doc)
3266: stepName = "SaveAs/native"
3267: doc.SaveAs(Path.Combine(RunFolder, id & nativeSuffix))
3268: stepName = "privacy/STEP"
3269: BlankProperties(doc)
3270: stepName = "SaveAs/STEP"
3271: doc.SaveAs(Path.Combine(RunFolder, id & ".step"))
3272: If nativeSuffix <> ".asm" Then CompleteStepBodies(app, doc, id, row)
                        For Each suffix As String In New String() {nativeSuffix, ".step"}
3274: Dim saved As New FileInfo(Path.Combine(RunFolder, id & suffix))
3275: If Not saved.Exists OrElse saved.Length = 0 Then Throw New Exception("Save did not produce " & id & suffix)
                        Next
                        row("status") = "ok"
                        row("error") = ""
                        row("files") = New String() {id & nativeSuffix, id & ".step"}
3280: If nativeSuffix<>".asm" Then acceptedMeasurements(id)=CType(row("measured"),Dictionary(Of String,Object))
                    End If
                Catch ex As Exception
                    LogDispatchFailure(ex, stepName)
3284: Dim location As Integer = Erl()
3285: If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
3286: Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex)
                    File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
3288: If CStr(row("status")) <> "fail" Then row("status") = If(ex.Data.Contains("ExpectationMismatch"),"fail",If(ex.Data.Contains("NotScripted"),"not_scripted","failed"))
3289: If nativeSuffix=".asm" Then row("joints")=jointRecords.ToArray()
                    row("error") = If(ex.Data.Contains("NotScripted"), SafeError(ex), errorText)
                Finally
3292: If doc IsNot Nothing Then
                        Try
3294: stepName = "Close"
3295: doc.Close(False, System.Reflection.Missing.Value, False)
                        Catch ex As Exception
3297: Dim errorText As String = id & ": Close: line " & CStr(Erl()) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = If(CStr(row("error")) = "", errorText, CStr(row("error")) & "; " & errorText)
                        End Try
                    End If
3303: If CStr(row("status")) = "ok" AndAlso nativeSuffix <> ".dft" Then
                        Try
                            Readback(app, id, nativeSuffix, row)
                        Catch ex As Exception
3307: Dim location As Integer = Erl()
3308: If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
3309: Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = errorText
                        End Try
                    End If
3315: If CStr(row("status")) = "failed" OrElse CStr(row("status")) = "fail" OrElse (CStr(row("status")) = "not_scripted" AndAlso CBool(design("scripted"))) Then
                        ' Close first: Windows may lock a partially saved document.
                        For Each suffix As String In New String() {nativeSuffix, ".step", ".pdf", ".dxf", ".zip"}
                            Try
                                File.Delete(Path.Combine(RunFolder, id & suffix))
                            Catch ex As Exception
3321: Dim errorText As String = id & ": cleanup: line " & CStr(Erl()) & ": " & SafeError(ex)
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
3343: Dim arc10, arc6, arc8, axial18, axial6, axis12, axis7, axisline11, axisline6, bend18, bend21, bend34, chamfer14, chamfer15, chamfer16, circle10, circle14, circle15, circle16, circle4, circle5, componentmodel10, componentmodel12, componentmodel13, componentmodel15, componentmodel16, componentmodel19, componentmodel20, componentmodel22, componentmodel23, componentmodel6, componentmodel7, componentmodel9, corner13, diagnostic13, diagnostic16, dimension11, dimension12, dimension13, dimension14, dimension15, dimension16, dimension17, dimension18, dimension19, dimension20, dimension21, dimension22, dimension24, dimension25, dimension28, dimension29, dimension5, dimension6, dimension7, dimension8, dimension9, edge10, edge12, edge13, edge14, edge15, edge16, edge23, edge26, edge27, edge28, edge29, edge7, extent13, face10, face11, face12, face13, face14, face15, face16, face17, face19, face20, face21, face22, face23, face24, face7, face8, face9, feature10, feature12, feature14, feature16, feature18, feature19, feature20, feature22, feature24, feature25, feature27, feature31, feature7, feature8, feature9, filename1, filename13, filename2, filename4, filename5, flange14, flange17, ground15, ground3, ground4, ground5, ground6, hem17, hole16, hole19, hole20, hole24, hole26, holedata15, holedata18, holedata19, holedata23, holedata25, line10, line11, line12, line13, line14, line15, line16, line17, line18, line19, line20, line21, line22, line23, line24, line25, line26, line27, line4, line5, line6, line7, line8, line9, mirror20, mirror27, mirror28, mirror33, model, occurrence14, occurrence2, occurrence3, occurrence4, occurrence5, occurrence6, path1, pattern19, pattern22, pattern23, plane1, plane10, plane11, plane12, plane13, plane14, plane15, plane16, plane17, plane18, plane19, plane2, plane20, plane21, plane22, plane24, plane25, plane26, plane27, plane3, plane32, plane4, plane5, point13, point16, point17, point21, point23, profile12, profile13, profile14, profile15, profile16, profile17, profile19, profile20, profile22, profile23, profile3, profile4, profile7, ps11, ps12, ps13, ps14, ps15, ps16, ps18, ps19, ps2, ps21, ps22, ps3, ps6, rebend20, rebend33, reference11, reference12, reference14, reference15, reference17, reference18, reference21, reference22, reference24, reference25, reference8, reference9, relation12, relation13, relation14, relation19, relation25, relation26, relation7, round13, round14, round15, round16, round17, round30, spline4, surface21, thinwall13, unbend16, validation10, validation12, validation14, validation16, validation17, validation18, validation20, validation21, validation22, validation23, validation24, validation26, validation30, validation5, validation6, validation7, validation8, vertex14, vertex15, volume11, volume12, volume13, volume14, volume15, volume16, volume17, volume18, volume19, volume20, volume21, volume22, volume23, volume24, volume25, volume26, volume27, volume28, volume29, volume31, volume32, volume34, volume35, volume6, volume7, volume8, volume9, width114, width215 As Object
3344: Dim array1, array10, array100, array101, array102, array103, array104, array105, array106, array107, array108, array109, array11, array110, array111, array112, array113, array114, array115, array116, array117, array118, array119, array12, array120, array121, array122, array123, array124, array125, array126, array127, array128, array129, array13, array130, array131, array132, array133, array134, array135, array136, array137, array138, array139, array14, array140, array141, array142, array143, array144, array145, array146, array147, array148, array149, array15, array150, array151, array152, array153, array154, array155, array156, array157, array158, array159, array16, array160, array161, array162, array163, array164, array165, array166, array167, array168, array169, array17, array170, array171, array172, array173, array174, array175, array176, array177, array178, array179, array18, array180, array181, array182, array183, array184, array185, array186, array187, array188, array189, array19, array190, array191, array192, array193, array194, array195, array196, array197, array198, array199, array2, array20, array200, array201, array202, array203, array204, array205, array206, array207, array208, array209, array21, array210, array211, array212, array213, array214, array215, array216, array217, array218, array219, array22, array220, array221, array222, array223, array224, array225, array226, array227, array228, array229, array23, array230, array231, array232, array233, array234, array235, array236, array237, array238, array239, array24, array240, array241, array242, array243, array244, array245, array246, array247, array248, array249, array25, array250, array251, array252, array253, array254, array255, array256, array257, array258, array259, array26, array260, array261, array262, array263, array264, array265, array266, array267, array268, array269, array27, array270, array271, array272, array273, array274, array275, array276, array277, array278, array279, array28, array280, array281, array282, array283, array284, array285, array286, array287, array288, array289, array29, array290, array291, array292, array293, array294, array295, array296, array297, array298, array299, array3, array30, array300, array301, array302, array303, array304, array305, array306, array307, array308, array309, array31, array310, array311, array312, array313, array314, array315, array316, array317, array318, array319, array32, array320, array321, array322, array323, array324, array325, array326, array327, array328, array329, array33, array330, array331, array332, array333, array334, array335, array34, array35, array36, array37, array38, array39, array4, array40, array41, array42, array43, array44, array45, array46, array47, array48, array49, array5, array50, array51, array52, array53, array54, array55, array56, array57, array58, array59, array6, array60, array61, array62, array63, array64, array65, array66, array67, array68, array69, array7, array70, array71, array72, array73, array74, array75, array76, array77, array78, array79, array8, array80, array81, array82, array83, array84, array85, array86, array87, array88, array89, array9, array90, array91, array92, array93, array94, array95, array96, array97, array98, array99 As Array
        Try
        flangeDiagnosticText = ""
        jointRecords.Clear()
        Select Case id
            Case "P01a"
3350: stepName = "helpers.BasePlane"
3351: plane1 = BasePlane(doc, "XY")
3352: stepName = "doc.ProfileSets.Add"
3353: ps2 = doc.ProfileSets.Add()
3354: stepName = "ps2.Profiles.Add"
3355: profile3 = ps2.Profiles.Add(plane1)
3356: stepName = "profile3.Lines2d.AddBy2Points"
3357: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3358: stepName = "profile3.Lines2d.AddBy2Points"
3359: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3360: stepName = "profile3.Lines2d.AddBy2Points"
3361: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3362: stepName = "profile3.Lines2d.AddBy2Points"
3363: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3364: stepName = "profile3.Relations2d.AddKeypoint"
3365: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3366: stepName = "profile3.Relations2d.AddKeypoint"
3367: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3368: stepName = "profile3.Relations2d.AddKeypoint"
3369: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3370: stepName = "profile3.Relations2d.AddKeypoint"
3371: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3372: stepName = "profile3.Relations2d.AddFix"
3373: profile3.Relations2d.AddFix(line4)
3374: stepName = "profile3.Relations2d.AddFix"
3375: profile3.Relations2d.AddFix(line6)
3376: stepName = "profile3.Dimensions.Constraint"
3377: profile3.Dimensions.Constraint = False
3378: stepName = "profile3.Dimensions.AddLength"
3379: dimension8 = profile3.Dimensions.AddLength(line4)
3380: stepName = "profile3.Dimensions.AddLength"
3381: dimension9 = profile3.Dimensions.AddLength(line5)
3382: stepName = "profile3.End"
3383: validation10 = profile3.[End](12)
3384: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3385: stepName = "profile3.Visible"
3386: profile3.Visible = False
3387: stepName = "helpers.BodyVolume"
3388: volume11 = BodyVolume(doc)
3389: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3390: array1 = TypedArray("Profile", New Object() {profile3})
3391: model = doc.Models.AddFiniteExtrudedProtrusion(1, array1, PlaneSide(plane1, 2, 2), 0.01)
3392: stepName = "helpers.CheckFeature"
3393: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3394: stepName = "model.ExtrudedProtrusions.Item"
3395: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P01b"
3397: stepName = "helpers.BasePlane"
3398: plane1 = BasePlane(doc, "XY")
3399: stepName = "doc.ProfileSets.Add"
3400: ps2 = doc.ProfileSets.Add()
3401: stepName = "ps2.Profiles.Add"
3402: profile3 = ps2.Profiles.Add(plane1)
3403: stepName = "profile3.Lines2d.AddBy2Points"
3404: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3405: stepName = "profile3.Lines2d.AddBy2Points"
3406: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3407: stepName = "profile3.Lines2d.AddBy2Points"
3408: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3409: stepName = "profile3.Lines2d.AddBy2Points"
3410: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3411: stepName = "profile3.Relations2d.AddKeypoint"
3412: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3413: stepName = "profile3.Relations2d.AddKeypoint"
3414: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3415: stepName = "profile3.Relations2d.AddKeypoint"
3416: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3417: stepName = "profile3.Relations2d.AddKeypoint"
3418: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3419: stepName = "profile3.Relations2d.AddFix"
3420: profile3.Relations2d.AddFix(line4)
3421: stepName = "profile3.Relations2d.AddFix"
3422: profile3.Relations2d.AddFix(line6)
3423: stepName = "profile3.Dimensions.Constraint"
3424: profile3.Dimensions.Constraint = False
3425: stepName = "profile3.Dimensions.AddLength"
3426: dimension8 = profile3.Dimensions.AddLength(line4)
3427: stepName = "profile3.Dimensions.AddLength"
3428: dimension9 = profile3.Dimensions.AddLength(line5)
3429: stepName = "profile3.End"
3430: validation10 = profile3.[End](12)
3431: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3432: stepName = "profile3.Visible"
3433: profile3.Visible = False
3434: stepName = "helpers.BodyVolume"
3435: volume11 = BodyVolume(doc)
3436: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3437: array2 = TypedArray("Profile", New Object() {profile3})
3438: model = doc.Models.AddFiniteExtrudedProtrusion(1, array2, PlaneSide(plane1, 2, 2), 0.012)
3439: stepName = "helpers.CheckFeature"
3440: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3441: stepName = "model.ExtrudedProtrusions.Item"
3442: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P02a"
3444: stepName = "helpers.BasePlane"
3445: plane1 = BasePlane(doc, "XZ")
3446: stepName = "doc.ProfileSets.Add"
3447: ps2 = doc.ProfileSets.Add()
3448: stepName = "ps2.Profiles.Add"
3449: profile3 = ps2.Profiles.Add(plane1)
3450: stepName = "profile3.Lines2d.AddBy2Points"
3451: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
3452: stepName = "profile3.Lines2d.AddBy2Points"
3453: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
3454: stepName = "profile3.Lines2d.AddBy2Points"
3455: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
3456: stepName = "profile3.Lines2d.AddBy2Points"
3457: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
3458: stepName = "profile3.Relations2d.AddKeypoint"
3459: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3460: stepName = "profile3.Relations2d.AddKeypoint"
3461: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3462: stepName = "profile3.Relations2d.AddKeypoint"
3463: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3464: stepName = "profile3.Relations2d.AddKeypoint"
3465: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3466: stepName = "profile3.Relations2d.AddFix"
3467: profile3.Relations2d.AddFix(line4)
3468: stepName = "profile3.Relations2d.AddFix"
3469: profile3.Relations2d.AddFix(line6)
3470: stepName = "profile3.Dimensions.Constraint"
3471: profile3.Dimensions.Constraint = False
3472: stepName = "profile3.Dimensions.AddLength"
3473: dimension8 = profile3.Dimensions.AddLength(line4)
3474: stepName = "profile3.Dimensions.AddLength"
3475: dimension9 = profile3.Dimensions.AddLength(line5)
3476: stepName = "profile3.End"
3477: validation10 = profile3.[End](12)
3478: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3479: stepName = "profile3.Visible"
3480: profile3.Visible = False
3481: stepName = "profile3.Lines2d.AddBy2Points"
3482: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
3483: stepName = "profile3.SetAxisOfRevolution"
3484: axis12 = profile3.SetAxisOfRevolution(axisline11)
3485: stepName = "helpers.BodyVolume"
3486: volume13 = BodyVolume(doc)
3487: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
3488: array3 = TypedArray("Profile", New Object() {profile3})
3489: model = doc.Models.AddFiniteRevolvedProtrusion(1, array3, axis12, 2, 6.283185307179586)
3490: stepName = "helpers.CheckFeature"
3491: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
3492: stepName = "model.RevolvedProtrusions.Item"
3493: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P02b"
3495: stepName = "helpers.BasePlane"
3496: plane1 = BasePlane(doc, "XZ")
3497: stepName = "doc.ProfileSets.Add"
3498: ps2 = doc.ProfileSets.Add()
3499: stepName = "ps2.Profiles.Add"
3500: profile3 = ps2.Profiles.Add(plane1)
3501: stepName = "profile3.Lines2d.AddBy2Points"
3502: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
3503: stepName = "profile3.Lines2d.AddBy2Points"
3504: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
3505: stepName = "profile3.Lines2d.AddBy2Points"
3506: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
3507: stepName = "profile3.Lines2d.AddBy2Points"
3508: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
3509: stepName = "profile3.Relations2d.AddKeypoint"
3510: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3511: stepName = "profile3.Relations2d.AddKeypoint"
3512: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3513: stepName = "profile3.Relations2d.AddKeypoint"
3514: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3515: stepName = "profile3.Relations2d.AddKeypoint"
3516: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3517: stepName = "profile3.Relations2d.AddFix"
3518: profile3.Relations2d.AddFix(line4)
3519: stepName = "profile3.Relations2d.AddFix"
3520: profile3.Relations2d.AddFix(line6)
3521: stepName = "profile3.Dimensions.Constraint"
3522: profile3.Dimensions.Constraint = False
3523: stepName = "profile3.Dimensions.AddLength"
3524: dimension8 = profile3.Dimensions.AddLength(line4)
3525: stepName = "profile3.Dimensions.AddLength"
3526: dimension9 = profile3.Dimensions.AddLength(line5)
3527: stepName = "profile3.End"
3528: validation10 = profile3.[End](12)
3529: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3530: stepName = "profile3.Visible"
3531: profile3.Visible = False
3532: stepName = "profile3.Lines2d.AddBy2Points"
3533: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
3534: stepName = "profile3.SetAxisOfRevolution"
3535: axis12 = profile3.SetAxisOfRevolution(axisline11)
3536: stepName = "helpers.BodyVolume"
3537: volume13 = BodyVolume(doc)
3538: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
3539: array4 = TypedArray("Profile", New Object() {profile3})
3540: model = doc.Models.AddFiniteRevolvedProtrusion(1, array4, axis12, 2, 4.71238898038469)
3541: stepName = "helpers.CheckFeature"
3542: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
3543: stepName = "model.RevolvedProtrusions.Item"
3544: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P03a"
3546: stepName = "helpers.BasePlane"
3547: plane1 = BasePlane(doc, "XY")
3548: stepName = "doc.ProfileSets.Add"
3549: ps2 = doc.ProfileSets.Add()
3550: stepName = "ps2.Profiles.Add"
3551: profile3 = ps2.Profiles.Add(plane1)
3552: stepName = "profile3.Lines2d.AddBy2Points"
3553: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3554: stepName = "profile3.Lines2d.AddBy2Points"
3555: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3556: stepName = "profile3.Lines2d.AddBy2Points"
3557: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3558: stepName = "profile3.Lines2d.AddBy2Points"
3559: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3560: stepName = "profile3.Relations2d.AddKeypoint"
3561: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3562: stepName = "profile3.Relations2d.AddKeypoint"
3563: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3564: stepName = "profile3.Relations2d.AddKeypoint"
3565: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3566: stepName = "profile3.Relations2d.AddKeypoint"
3567: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3568: stepName = "profile3.Relations2d.AddFix"
3569: profile3.Relations2d.AddFix(line4)
3570: stepName = "profile3.Relations2d.AddFix"
3571: profile3.Relations2d.AddFix(line6)
3572: stepName = "profile3.Dimensions.Constraint"
3573: profile3.Dimensions.Constraint = False
3574: stepName = "profile3.Dimensions.AddLength"
3575: dimension8 = profile3.Dimensions.AddLength(line4)
3576: stepName = "profile3.Dimensions.AddLength"
3577: dimension9 = profile3.Dimensions.AddLength(line5)
3578: stepName = "profile3.End"
3579: validation10 = profile3.[End](12)
3580: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3581: stepName = "profile3.Visible"
3582: profile3.Visible = False
3583: stepName = "helpers.BodyVolume"
3584: volume11 = BodyVolume(doc)
3585: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3586: array5 = TypedArray("Profile", New Object() {profile3})
3587: model = doc.Models.AddFiniteExtrudedProtrusion(1, array5, PlaneSide(plane1, 2, 2), 0.01)
3588: stepName = "helpers.CheckFeature"
3589: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3590: stepName = "model.ExtrudedProtrusions.Item"
3591: feature12 = model.ExtrudedProtrusions.Item(1)
3592: stepName = "helpers.FaceAt"
3593: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
3594: stepName = "doc.RefPlanes.AddParallelByDistance"
3595: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3596: stepName = "doc.ProfileSets.Add"
3597: ps15 = doc.ProfileSets.Add()
3598: stepName = "ps15.Profiles.Add"
3599: profile16 = ps15.Profiles.Add(plane14)
3600: stepName = "profile16.Holes2d.Add"
3601: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
3602: stepName = "profile16.End"
3603: validation18 = profile16.[End](1)
3604: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
3605: stepName = "profile16.Visible"
3606: profile16.Visible = False
3607: stepName = "doc.HoleDataCollection.Add"
3608: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
3609: stepName = "helpers.BodyVolume"
3610: volume21 = BodyVolume(doc)
3611: stepName = "model.Holes.AddThroughAll"
3612: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
3613: stepName = "helpers.CheckFeature"
3614: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P03b"
3616: stepName = "helpers.BasePlane"
3617: plane1 = BasePlane(doc, "XY")
3618: stepName = "doc.ProfileSets.Add"
3619: ps2 = doc.ProfileSets.Add()
3620: stepName = "ps2.Profiles.Add"
3621: profile3 = ps2.Profiles.Add(plane1)
3622: stepName = "profile3.Lines2d.AddBy2Points"
3623: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3624: stepName = "profile3.Lines2d.AddBy2Points"
3625: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3626: stepName = "profile3.Lines2d.AddBy2Points"
3627: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3628: stepName = "profile3.Lines2d.AddBy2Points"
3629: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3630: stepName = "profile3.Relations2d.AddKeypoint"
3631: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3632: stepName = "profile3.Relations2d.AddKeypoint"
3633: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3634: stepName = "profile3.Relations2d.AddKeypoint"
3635: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3636: stepName = "profile3.Relations2d.AddKeypoint"
3637: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3638: stepName = "profile3.Relations2d.AddFix"
3639: profile3.Relations2d.AddFix(line4)
3640: stepName = "profile3.Relations2d.AddFix"
3641: profile3.Relations2d.AddFix(line6)
3642: stepName = "profile3.Dimensions.Constraint"
3643: profile3.Dimensions.Constraint = False
3644: stepName = "profile3.Dimensions.AddLength"
3645: dimension8 = profile3.Dimensions.AddLength(line4)
3646: stepName = "profile3.Dimensions.AddLength"
3647: dimension9 = profile3.Dimensions.AddLength(line5)
3648: stepName = "profile3.End"
3649: validation10 = profile3.[End](12)
3650: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3651: stepName = "profile3.Visible"
3652: profile3.Visible = False
3653: stepName = "helpers.BodyVolume"
3654: volume11 = BodyVolume(doc)
3655: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3656: array6 = TypedArray("Profile", New Object() {profile3})
3657: model = doc.Models.AddFiniteExtrudedProtrusion(1, array6, PlaneSide(plane1, 2, 2), 0.01)
3658: stepName = "helpers.CheckFeature"
3659: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3660: stepName = "model.ExtrudedProtrusions.Item"
3661: feature12 = model.ExtrudedProtrusions.Item(1)
3662: stepName = "helpers.FaceAt"
3663: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
3664: stepName = "doc.RefPlanes.AddParallelByDistance"
3665: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3666: stepName = "doc.ProfileSets.Add"
3667: ps15 = doc.ProfileSets.Add()
3668: stepName = "ps15.Profiles.Add"
3669: profile16 = ps15.Profiles.Add(plane14)
3670: stepName = "profile16.Holes2d.Add"
3671: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
3672: stepName = "profile16.End"
3673: validation18 = profile16.[End](1)
3674: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
3675: stepName = "profile16.Visible"
3676: profile16.Visible = False
3677: stepName = "doc.HoleDataCollection.Add"
3678: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igCounterboreHole"), 0.005, 0.009, 0.003, 0.0, 0.0, 0)
3679: stepName = "helpers.BodyVolume"
3680: volume21 = BodyVolume(doc)
3681: stepName = "model.Holes.AddThroughAll"
3682: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
3683: stepName = "helpers.CheckFeature"
3684: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P04a"
3686: stepName = "helpers.BasePlane"
3687: plane1 = BasePlane(doc, "XY")
3688: stepName = "doc.ProfileSets.Add"
3689: ps2 = doc.ProfileSets.Add()
3690: stepName = "ps2.Profiles.Add"
3691: profile3 = ps2.Profiles.Add(plane1)
3692: stepName = "profile3.Lines2d.AddBy2Points"
3693: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3694: stepName = "profile3.Lines2d.AddBy2Points"
3695: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3696: stepName = "profile3.Lines2d.AddBy2Points"
3697: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3698: stepName = "profile3.Lines2d.AddBy2Points"
3699: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3700: stepName = "profile3.Relations2d.AddKeypoint"
3701: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3702: stepName = "profile3.Relations2d.AddKeypoint"
3703: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3704: stepName = "profile3.Relations2d.AddKeypoint"
3705: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3706: stepName = "profile3.Relations2d.AddKeypoint"
3707: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3708: stepName = "profile3.Relations2d.AddFix"
3709: profile3.Relations2d.AddFix(line4)
3710: stepName = "profile3.Relations2d.AddFix"
3711: profile3.Relations2d.AddFix(line6)
3712: stepName = "profile3.Dimensions.Constraint"
3713: profile3.Dimensions.Constraint = False
3714: stepName = "profile3.Dimensions.AddLength"
3715: dimension8 = profile3.Dimensions.AddLength(line4)
3716: stepName = "profile3.Dimensions.AddLength"
3717: dimension9 = profile3.Dimensions.AddLength(line5)
3718: stepName = "profile3.End"
3719: validation10 = profile3.[End](12)
3720: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3721: stepName = "profile3.Visible"
3722: profile3.Visible = False
3723: stepName = "helpers.BodyVolume"
3724: volume11 = BodyVolume(doc)
3725: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3726: array7 = TypedArray("Profile", New Object() {profile3})
3727: model = doc.Models.AddFiniteExtrudedProtrusion(1, array7, PlaneSide(plane1, 2, 2), 0.01)
3728: stepName = "helpers.CheckFeature"
3729: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3730: stepName = "model.ExtrudedProtrusions.Item"
3731: feature12 = model.ExtrudedProtrusions.Item(1)
3732: stepName = "helpers.EdgeAt"
3733: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3734: stepName = "helpers.BodyVolume"
3735: volume15 = BodyVolume(doc)
3736: stepName = "model.Rounds.Add"
3737: array8 = TypedArray("Edge", New Object() {edge13})
3738: array9 = TypedArray("Double", New Object() {0.002})
3739: round14 = model.Rounds.Add(1, array8, array9)
3740: stepName = "helpers.CheckFeature"
3741: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04b"
3743: stepName = "helpers.BasePlane"
3744: plane1 = BasePlane(doc, "XY")
3745: stepName = "doc.ProfileSets.Add"
3746: ps2 = doc.ProfileSets.Add()
3747: stepName = "ps2.Profiles.Add"
3748: profile3 = ps2.Profiles.Add(plane1)
3749: stepName = "profile3.Lines2d.AddBy2Points"
3750: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3751: stepName = "profile3.Lines2d.AddBy2Points"
3752: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3753: stepName = "profile3.Lines2d.AddBy2Points"
3754: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3755: stepName = "profile3.Lines2d.AddBy2Points"
3756: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3757: stepName = "profile3.Relations2d.AddKeypoint"
3758: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3759: stepName = "profile3.Relations2d.AddKeypoint"
3760: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3761: stepName = "profile3.Relations2d.AddKeypoint"
3762: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3763: stepName = "profile3.Relations2d.AddKeypoint"
3764: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3765: stepName = "profile3.Relations2d.AddFix"
3766: profile3.Relations2d.AddFix(line4)
3767: stepName = "profile3.Relations2d.AddFix"
3768: profile3.Relations2d.AddFix(line6)
3769: stepName = "profile3.Dimensions.Constraint"
3770: profile3.Dimensions.Constraint = False
3771: stepName = "profile3.Dimensions.AddLength"
3772: dimension8 = profile3.Dimensions.AddLength(line4)
3773: stepName = "profile3.Dimensions.AddLength"
3774: dimension9 = profile3.Dimensions.AddLength(line5)
3775: stepName = "profile3.End"
3776: validation10 = profile3.[End](12)
3777: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3778: stepName = "profile3.Visible"
3779: profile3.Visible = False
3780: stepName = "helpers.BodyVolume"
3781: volume11 = BodyVolume(doc)
3782: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3783: array10 = TypedArray("Profile", New Object() {profile3})
3784: model = doc.Models.AddFiniteExtrudedProtrusion(1, array10, PlaneSide(plane1, 2, 2), 0.01)
3785: stepName = "helpers.CheckFeature"
3786: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3787: stepName = "model.ExtrudedProtrusions.Item"
3788: feature12 = model.ExtrudedProtrusions.Item(1)
3789: stepName = "helpers.EdgeAt"
3790: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3791: stepName = "helpers.BodyVolume"
3792: volume15 = BodyVolume(doc)
3793: stepName = "model.Rounds.Add"
3794: array11 = TypedArray("Edge", New Object() {edge13})
3795: array12 = TypedArray("Double", New Object() {0.003})
3796: round14 = model.Rounds.Add(1, array11, array12)
3797: stepName = "helpers.CheckFeature"
3798: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04c"
3800: stepName = "helpers.BasePlane"
3801: plane1 = BasePlane(doc, "XY")
3802: stepName = "doc.ProfileSets.Add"
3803: ps2 = doc.ProfileSets.Add()
3804: stepName = "ps2.Profiles.Add"
3805: profile3 = ps2.Profiles.Add(plane1)
3806: stepName = "profile3.Lines2d.AddBy2Points"
3807: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3808: stepName = "profile3.Lines2d.AddBy2Points"
3809: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3810: stepName = "profile3.Lines2d.AddBy2Points"
3811: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3812: stepName = "profile3.Lines2d.AddBy2Points"
3813: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3814: stepName = "profile3.Relations2d.AddKeypoint"
3815: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3816: stepName = "profile3.Relations2d.AddKeypoint"
3817: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3818: stepName = "profile3.Relations2d.AddKeypoint"
3819: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3820: stepName = "profile3.Relations2d.AddKeypoint"
3821: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3822: stepName = "profile3.Relations2d.AddFix"
3823: profile3.Relations2d.AddFix(line4)
3824: stepName = "profile3.Relations2d.AddFix"
3825: profile3.Relations2d.AddFix(line6)
3826: stepName = "profile3.Dimensions.Constraint"
3827: profile3.Dimensions.Constraint = False
3828: stepName = "profile3.Dimensions.AddLength"
3829: dimension8 = profile3.Dimensions.AddLength(line4)
3830: stepName = "profile3.Dimensions.AddLength"
3831: dimension9 = profile3.Dimensions.AddLength(line5)
3832: stepName = "profile3.End"
3833: validation10 = profile3.[End](12)
3834: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3835: stepName = "profile3.Visible"
3836: profile3.Visible = False
3837: stepName = "helpers.BodyVolume"
3838: volume11 = BodyVolume(doc)
3839: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3840: array13 = TypedArray("Profile", New Object() {profile3})
3841: model = doc.Models.AddFiniteExtrudedProtrusion(1, array13, PlaneSide(plane1, 2, 2), 0.01)
3842: stepName = "helpers.CheckFeature"
3843: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3844: stepName = "model.ExtrudedProtrusions.Item"
3845: feature12 = model.ExtrudedProtrusions.Item(1)
3846: stepName = "helpers.EdgeAt"
3847: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3848: stepName = "helpers.EdgeAt"
3849: edge14 = EdgeAt(model, -0.01, 0.015, 0.005, 2)
3850: stepName = "helpers.BodyVolume"
3851: volume16 = BodyVolume(doc)
3852: stepName = "model.Rounds.Add"
3853: array14 = TypedArray("Edge", New Object() {edge13, edge14})
3854: array15 = TypedArray("Double", New Object() {0.002, 0.002})
3855: round15 = model.Rounds.Add(2, array14, array15)
3856: stepName = "helpers.CheckFeature"
3857: CheckFeature(doc, round15, volume16, "change", "model.Rounds.Add", False)
            Case "P04d"
3859: stepName = "helpers.BasePlane"
3860: plane1 = BasePlane(doc, "XY")
3861: stepName = "doc.ProfileSets.Add"
3862: ps2 = doc.ProfileSets.Add()
3863: stepName = "ps2.Profiles.Add"
3864: profile3 = ps2.Profiles.Add(plane1)
3865: stepName = "profile3.Lines2d.AddBy2Points"
3866: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3867: stepName = "profile3.Lines2d.AddBy2Points"
3868: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3869: stepName = "profile3.Lines2d.AddBy2Points"
3870: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3871: stepName = "profile3.Lines2d.AddBy2Points"
3872: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3873: stepName = "profile3.Relations2d.AddKeypoint"
3874: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3875: stepName = "profile3.Relations2d.AddKeypoint"
3876: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3877: stepName = "profile3.Relations2d.AddKeypoint"
3878: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3879: stepName = "profile3.Relations2d.AddKeypoint"
3880: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3881: stepName = "profile3.Relations2d.AddFix"
3882: profile3.Relations2d.AddFix(line4)
3883: stepName = "profile3.Relations2d.AddFix"
3884: profile3.Relations2d.AddFix(line6)
3885: stepName = "profile3.Dimensions.Constraint"
3886: profile3.Dimensions.Constraint = False
3887: stepName = "profile3.Dimensions.AddLength"
3888: dimension8 = profile3.Dimensions.AddLength(line4)
3889: stepName = "profile3.Dimensions.AddLength"
3890: dimension9 = profile3.Dimensions.AddLength(line5)
3891: stepName = "profile3.End"
3892: validation10 = profile3.[End](12)
3893: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3894: stepName = "profile3.Visible"
3895: profile3.Visible = False
3896: stepName = "helpers.BodyVolume"
3897: volume11 = BodyVolume(doc)
3898: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3899: array16 = TypedArray("Profile", New Object() {profile3})
3900: model = doc.Models.AddFiniteExtrudedProtrusion(1, array16, PlaneSide(plane1, 2, 2), 0.01)
3901: stepName = "helpers.CheckFeature"
3902: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3903: stepName = "model.ExtrudedProtrusions.Item"
3904: feature12 = model.ExtrudedProtrusions.Item(1)
3905: stepName = "helpers.EdgeAt"
3906: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3907: stepName = "helpers.VertexAt"
3908: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
3909: stepName = "helpers.VertexAt"
3910: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
3911: stepName = "helpers.BodyVolume"
3912: volume17 = BodyVolume(doc)
3913: stepName = "model.Rounds.AddVariable"
3914: array17 = TypedArray("Edge", New Object() {edge13})
3915: array18 = TypedArray("Vertex", New Object() {vertex14, vertex15})
3916: array19 = TypedArray("Double", New Object() {0.001, 0.003})
3917: round16 = model.Rounds.AddVariable(1, array17, 2, array18, array19)
3918: stepName = "helpers.CheckFeature"
3919: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P04e"
3921: stepName = "helpers.BasePlane"
3922: plane1 = BasePlane(doc, "XY")
3923: stepName = "doc.ProfileSets.Add"
3924: ps2 = doc.ProfileSets.Add()
3925: stepName = "ps2.Profiles.Add"
3926: profile3 = ps2.Profiles.Add(plane1)
3927: stepName = "profile3.Lines2d.AddBy2Points"
3928: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3929: stepName = "profile3.Lines2d.AddBy2Points"
3930: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3931: stepName = "profile3.Lines2d.AddBy2Points"
3932: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3933: stepName = "profile3.Lines2d.AddBy2Points"
3934: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3935: stepName = "profile3.Relations2d.AddKeypoint"
3936: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3937: stepName = "profile3.Relations2d.AddKeypoint"
3938: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3939: stepName = "profile3.Relations2d.AddKeypoint"
3940: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3941: stepName = "profile3.Relations2d.AddKeypoint"
3942: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3943: stepName = "profile3.Relations2d.AddFix"
3944: profile3.Relations2d.AddFix(line4)
3945: stepName = "profile3.Relations2d.AddFix"
3946: profile3.Relations2d.AddFix(line6)
3947: stepName = "profile3.Dimensions.Constraint"
3948: profile3.Dimensions.Constraint = False
3949: stepName = "profile3.Dimensions.AddLength"
3950: dimension8 = profile3.Dimensions.AddLength(line4)
3951: stepName = "profile3.Dimensions.AddLength"
3952: dimension9 = profile3.Dimensions.AddLength(line5)
3953: stepName = "profile3.End"
3954: validation10 = profile3.[End](12)
3955: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3956: stepName = "profile3.Visible"
3957: profile3.Visible = False
3958: stepName = "helpers.BodyVolume"
3959: volume11 = BodyVolume(doc)
3960: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3961: array20 = TypedArray("Profile", New Object() {profile3})
3962: model = doc.Models.AddFiniteExtrudedProtrusion(1, array20, PlaneSide(plane1, 2, 2), 0.01)
3963: stepName = "helpers.CheckFeature"
3964: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3965: stepName = "model.ExtrudedProtrusions.Item"
3966: feature12 = model.ExtrudedProtrusions.Item(1)
3967: stepName = "helpers.EdgeAt"
3968: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3969: stepName = "helpers.VertexAt"
3970: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
3971: stepName = "helpers.VertexAt"
3972: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
3973: stepName = "helpers.BodyVolume"
3974: volume17 = BodyVolume(doc)
3975: stepName = "model.Rounds.AddVariable"
3976: array21 = TypedArray("Edge", New Object() {edge13})
3977: array22 = TypedArray("Vertex", New Object() {vertex14, vertex15})
3978: array23 = TypedArray("Double", New Object() {0.003, 0.001})
3979: round16 = model.Rounds.AddVariable(1, array21, 2, array22, array23)
3980: stepName = "helpers.CheckFeature"
3981: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P05a"
3983: stepName = "helpers.BasePlane"
3984: plane1 = BasePlane(doc, "XY")
3985: stepName = "doc.ProfileSets.Add"
3986: ps2 = doc.ProfileSets.Add()
3987: stepName = "ps2.Profiles.Add"
3988: profile3 = ps2.Profiles.Add(plane1)
3989: stepName = "profile3.Lines2d.AddBy2Points"
3990: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3991: stepName = "profile3.Lines2d.AddBy2Points"
3992: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3993: stepName = "profile3.Lines2d.AddBy2Points"
3994: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3995: stepName = "profile3.Lines2d.AddBy2Points"
3996: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3997: stepName = "profile3.Relations2d.AddKeypoint"
3998: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3999: stepName = "profile3.Relations2d.AddKeypoint"
4000: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4001: stepName = "profile3.Relations2d.AddKeypoint"
4002: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4003: stepName = "profile3.Relations2d.AddKeypoint"
4004: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4005: stepName = "profile3.Relations2d.AddFix"
4006: profile3.Relations2d.AddFix(line4)
4007: stepName = "profile3.Relations2d.AddFix"
4008: profile3.Relations2d.AddFix(line6)
4009: stepName = "profile3.Dimensions.Constraint"
4010: profile3.Dimensions.Constraint = False
4011: stepName = "profile3.Dimensions.AddLength"
4012: dimension8 = profile3.Dimensions.AddLength(line4)
4013: stepName = "profile3.Dimensions.AddLength"
4014: dimension9 = profile3.Dimensions.AddLength(line5)
4015: stepName = "profile3.End"
4016: validation10 = profile3.[End](12)
4017: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4018: stepName = "profile3.Visible"
4019: profile3.Visible = False
4020: stepName = "helpers.BodyVolume"
4021: volume11 = BodyVolume(doc)
4022: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4023: array24 = TypedArray("Profile", New Object() {profile3})
4024: model = doc.Models.AddFiniteExtrudedProtrusion(1, array24, PlaneSide(plane1, 2, 2), 0.01)
4025: stepName = "helpers.CheckFeature"
4026: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4027: stepName = "model.ExtrudedProtrusions.Item"
4028: feature12 = model.ExtrudedProtrusions.Item(1)
4029: stepName = "helpers.EdgeAt"
4030: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4031: stepName = "helpers.BodyVolume"
4032: volume15 = BodyVolume(doc)
4033: stepName = "model.Chamfers.AddEqualSetback"
4034: array25 = TypedArray("Edge", New Object() {edge13})
4035: chamfer14 = model.Chamfers.AddEqualSetback(1, array25, 0.001)
4036: stepName = "helpers.CheckFeature"
4037: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05b"
4039: stepName = "helpers.BasePlane"
4040: plane1 = BasePlane(doc, "XY")
4041: stepName = "doc.ProfileSets.Add"
4042: ps2 = doc.ProfileSets.Add()
4043: stepName = "ps2.Profiles.Add"
4044: profile3 = ps2.Profiles.Add(plane1)
4045: stepName = "profile3.Lines2d.AddBy2Points"
4046: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4047: stepName = "profile3.Lines2d.AddBy2Points"
4048: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4049: stepName = "profile3.Lines2d.AddBy2Points"
4050: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4051: stepName = "profile3.Lines2d.AddBy2Points"
4052: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4053: stepName = "profile3.Relations2d.AddKeypoint"
4054: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4055: stepName = "profile3.Relations2d.AddKeypoint"
4056: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4057: stepName = "profile3.Relations2d.AddKeypoint"
4058: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4059: stepName = "profile3.Relations2d.AddKeypoint"
4060: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4061: stepName = "profile3.Relations2d.AddFix"
4062: profile3.Relations2d.AddFix(line4)
4063: stepName = "profile3.Relations2d.AddFix"
4064: profile3.Relations2d.AddFix(line6)
4065: stepName = "profile3.Dimensions.Constraint"
4066: profile3.Dimensions.Constraint = False
4067: stepName = "profile3.Dimensions.AddLength"
4068: dimension8 = profile3.Dimensions.AddLength(line4)
4069: stepName = "profile3.Dimensions.AddLength"
4070: dimension9 = profile3.Dimensions.AddLength(line5)
4071: stepName = "profile3.End"
4072: validation10 = profile3.[End](12)
4073: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4074: stepName = "profile3.Visible"
4075: profile3.Visible = False
4076: stepName = "helpers.BodyVolume"
4077: volume11 = BodyVolume(doc)
4078: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4079: array26 = TypedArray("Profile", New Object() {profile3})
4080: model = doc.Models.AddFiniteExtrudedProtrusion(1, array26, PlaneSide(plane1, 2, 2), 0.01)
4081: stepName = "helpers.CheckFeature"
4082: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4083: stepName = "model.ExtrudedProtrusions.Item"
4084: feature12 = model.ExtrudedProtrusions.Item(1)
4085: stepName = "helpers.EdgeAt"
4086: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4087: stepName = "helpers.BodyVolume"
4088: volume15 = BodyVolume(doc)
4089: stepName = "model.Chamfers.AddEqualSetback"
4090: array27 = TypedArray("Edge", New Object() {edge13})
4091: chamfer14 = model.Chamfers.AddEqualSetback(1, array27, 0.0015)
4092: stepName = "helpers.CheckFeature"
4093: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05c"
4095: stepName = "helpers.BasePlane"
4096: plane1 = BasePlane(doc, "XY")
4097: stepName = "doc.ProfileSets.Add"
4098: ps2 = doc.ProfileSets.Add()
4099: stepName = "ps2.Profiles.Add"
4100: profile3 = ps2.Profiles.Add(plane1)
4101: stepName = "profile3.Lines2d.AddBy2Points"
4102: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4103: stepName = "profile3.Lines2d.AddBy2Points"
4104: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4105: stepName = "profile3.Lines2d.AddBy2Points"
4106: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4107: stepName = "profile3.Lines2d.AddBy2Points"
4108: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4109: stepName = "profile3.Relations2d.AddKeypoint"
4110: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4111: stepName = "profile3.Relations2d.AddKeypoint"
4112: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4113: stepName = "profile3.Relations2d.AddKeypoint"
4114: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4115: stepName = "profile3.Relations2d.AddKeypoint"
4116: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4117: stepName = "profile3.Relations2d.AddFix"
4118: profile3.Relations2d.AddFix(line4)
4119: stepName = "profile3.Relations2d.AddFix"
4120: profile3.Relations2d.AddFix(line6)
4121: stepName = "profile3.Dimensions.Constraint"
4122: profile3.Dimensions.Constraint = False
4123: stepName = "profile3.Dimensions.AddLength"
4124: dimension8 = profile3.Dimensions.AddLength(line4)
4125: stepName = "profile3.Dimensions.AddLength"
4126: dimension9 = profile3.Dimensions.AddLength(line5)
4127: stepName = "profile3.End"
4128: validation10 = profile3.[End](12)
4129: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4130: stepName = "profile3.Visible"
4131: profile3.Visible = False
4132: stepName = "helpers.BodyVolume"
4133: volume11 = BodyVolume(doc)
4134: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4135: array28 = TypedArray("Profile", New Object() {profile3})
4136: model = doc.Models.AddFiniteExtrudedProtrusion(1, array28, PlaneSide(plane1, 2, 2), 0.01)
4137: stepName = "helpers.CheckFeature"
4138: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4139: stepName = "model.ExtrudedProtrusions.Item"
4140: feature12 = model.ExtrudedProtrusions.Item(1)
4141: stepName = "helpers.EdgeAt"
4142: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4143: stepName = "helpers.ChamferFace"
4144: face14 = ChamferFace(model, edge13, False)
4145: stepName = "helpers.BodyVolume"
4146: volume16 = BodyVolume(doc)
4147: stepName = "model.Chamfers.AddUnequalSetback"
4148: array29 = TypedArray("Edge", New Object() {edge13})
4149: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array29, 0.001, 0.002)
4150: stepName = "helpers.CheckFeature"
4151: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05d"
4153: stepName = "helpers.BasePlane"
4154: plane1 = BasePlane(doc, "XY")
4155: stepName = "doc.ProfileSets.Add"
4156: ps2 = doc.ProfileSets.Add()
4157: stepName = "ps2.Profiles.Add"
4158: profile3 = ps2.Profiles.Add(plane1)
4159: stepName = "profile3.Lines2d.AddBy2Points"
4160: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4161: stepName = "profile3.Lines2d.AddBy2Points"
4162: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4163: stepName = "profile3.Lines2d.AddBy2Points"
4164: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4165: stepName = "profile3.Lines2d.AddBy2Points"
4166: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4167: stepName = "profile3.Relations2d.AddKeypoint"
4168: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4169: stepName = "profile3.Relations2d.AddKeypoint"
4170: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4171: stepName = "profile3.Relations2d.AddKeypoint"
4172: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4173: stepName = "profile3.Relations2d.AddKeypoint"
4174: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4175: stepName = "profile3.Relations2d.AddFix"
4176: profile3.Relations2d.AddFix(line4)
4177: stepName = "profile3.Relations2d.AddFix"
4178: profile3.Relations2d.AddFix(line6)
4179: stepName = "profile3.Dimensions.Constraint"
4180: profile3.Dimensions.Constraint = False
4181: stepName = "profile3.Dimensions.AddLength"
4182: dimension8 = profile3.Dimensions.AddLength(line4)
4183: stepName = "profile3.Dimensions.AddLength"
4184: dimension9 = profile3.Dimensions.AddLength(line5)
4185: stepName = "profile3.End"
4186: validation10 = profile3.[End](12)
4187: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4188: stepName = "profile3.Visible"
4189: profile3.Visible = False
4190: stepName = "helpers.BodyVolume"
4191: volume11 = BodyVolume(doc)
4192: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4193: array30 = TypedArray("Profile", New Object() {profile3})
4194: model = doc.Models.AddFiniteExtrudedProtrusion(1, array30, PlaneSide(plane1, 2, 2), 0.01)
4195: stepName = "helpers.CheckFeature"
4196: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4197: stepName = "model.ExtrudedProtrusions.Item"
4198: feature12 = model.ExtrudedProtrusions.Item(1)
4199: stepName = "helpers.EdgeAt"
4200: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4201: stepName = "helpers.ChamferFace"
4202: face14 = ChamferFace(model, edge13, True)
4203: stepName = "helpers.BodyVolume"
4204: volume16 = BodyVolume(doc)
4205: stepName = "model.Chamfers.AddUnequalSetback"
4206: array31 = TypedArray("Edge", New Object() {edge13})
4207: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array31, 0.001, 0.002)
4208: stepName = "helpers.CheckFeature"
4209: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05e"
4211: stepName = "helpers.BasePlane"
4212: plane1 = BasePlane(doc, "XY")
4213: stepName = "doc.ProfileSets.Add"
4214: ps2 = doc.ProfileSets.Add()
4215: stepName = "ps2.Profiles.Add"
4216: profile3 = ps2.Profiles.Add(plane1)
4217: stepName = "profile3.Lines2d.AddBy2Points"
4218: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4219: stepName = "profile3.Lines2d.AddBy2Points"
4220: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4221: stepName = "profile3.Lines2d.AddBy2Points"
4222: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4223: stepName = "profile3.Lines2d.AddBy2Points"
4224: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4225: stepName = "profile3.Relations2d.AddKeypoint"
4226: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4227: stepName = "profile3.Relations2d.AddKeypoint"
4228: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4229: stepName = "profile3.Relations2d.AddKeypoint"
4230: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4231: stepName = "profile3.Relations2d.AddKeypoint"
4232: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4233: stepName = "profile3.Relations2d.AddFix"
4234: profile3.Relations2d.AddFix(line4)
4235: stepName = "profile3.Relations2d.AddFix"
4236: profile3.Relations2d.AddFix(line6)
4237: stepName = "profile3.Dimensions.Constraint"
4238: profile3.Dimensions.Constraint = False
4239: stepName = "profile3.Dimensions.AddLength"
4240: dimension8 = profile3.Dimensions.AddLength(line4)
4241: stepName = "profile3.Dimensions.AddLength"
4242: dimension9 = profile3.Dimensions.AddLength(line5)
4243: stepName = "profile3.End"
4244: validation10 = profile3.[End](12)
4245: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4246: stepName = "profile3.Visible"
4247: profile3.Visible = False
4248: stepName = "helpers.BodyVolume"
4249: volume11 = BodyVolume(doc)
4250: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4251: array32 = TypedArray("Profile", New Object() {profile3})
4252: model = doc.Models.AddFiniteExtrudedProtrusion(1, array32, PlaneSide(plane1, 2, 2), 0.01)
4253: stepName = "helpers.CheckFeature"
4254: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4255: stepName = "model.ExtrudedProtrusions.Item"
4256: feature12 = model.ExtrudedProtrusions.Item(1)
4257: stepName = "helpers.EdgeAt"
4258: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4259: stepName = "helpers.FaceAt"
4260: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
4261: stepName = "helpers.BodyVolume"
4262: volume16 = BodyVolume(doc)
4263: stepName = "model.Chamfers.AddSetbackAngle"
4264: array33 = TypedArray("Edge", New Object() {edge13})
4265: chamfer15 = model.Chamfers.AddSetbackAngle(face14, 1, array33, 0.002, 0.5235987755982988)
4266: stepName = "helpers.CheckFeature"
4267: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P05f"
4269: stepName = "helpers.BasePlane"
4270: plane1 = BasePlane(doc, "XY")
4271: stepName = "doc.ProfileSets.Add"
4272: ps2 = doc.ProfileSets.Add()
4273: stepName = "ps2.Profiles.Add"
4274: profile3 = ps2.Profiles.Add(plane1)
4275: stepName = "profile3.Lines2d.AddBy2Points"
4276: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4277: stepName = "profile3.Lines2d.AddBy2Points"
4278: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4279: stepName = "profile3.Lines2d.AddBy2Points"
4280: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4281: stepName = "profile3.Lines2d.AddBy2Points"
4282: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4283: stepName = "profile3.Relations2d.AddKeypoint"
4284: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4285: stepName = "profile3.Relations2d.AddKeypoint"
4286: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4287: stepName = "profile3.Relations2d.AddKeypoint"
4288: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4289: stepName = "profile3.Relations2d.AddKeypoint"
4290: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4291: stepName = "profile3.Relations2d.AddFix"
4292: profile3.Relations2d.AddFix(line4)
4293: stepName = "profile3.Relations2d.AddFix"
4294: profile3.Relations2d.AddFix(line6)
4295: stepName = "profile3.Dimensions.Constraint"
4296: profile3.Dimensions.Constraint = False
4297: stepName = "profile3.Dimensions.AddLength"
4298: dimension8 = profile3.Dimensions.AddLength(line4)
4299: stepName = "profile3.Dimensions.AddLength"
4300: dimension9 = profile3.Dimensions.AddLength(line5)
4301: stepName = "profile3.End"
4302: validation10 = profile3.[End](12)
4303: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4304: stepName = "profile3.Visible"
4305: profile3.Visible = False
4306: stepName = "helpers.BodyVolume"
4307: volume11 = BodyVolume(doc)
4308: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4309: array34 = TypedArray("Profile", New Object() {profile3})
4310: model = doc.Models.AddFiniteExtrudedProtrusion(1, array34, PlaneSide(plane1, 2, 2), 0.01)
4311: stepName = "helpers.CheckFeature"
4312: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4313: stepName = "model.ExtrudedProtrusions.Item"
4314: feature12 = model.ExtrudedProtrusions.Item(1)
4315: stepName = "helpers.EdgeAt"
4316: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
4317: stepName = "helpers.FaceAt"
4318: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
4319: stepName = "helpers.OtherFace"
4320: face15 = OtherFace(model, edge13, face14)
4321: stepName = "helpers.BodyVolume"
4322: volume17 = BodyVolume(doc)
4323: stepName = "model.Chamfers.AddSetbackAngle"
4324: array35 = TypedArray("Edge", New Object() {edge13})
4325: chamfer16 = model.Chamfers.AddSetbackAngle(face15, 1, array35, 0.002, 0.5235987755982988)
4326: stepName = "helpers.CheckFeature"
4327: CheckFeature(doc, chamfer16, volume17, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P06a"
4329: stepName = "helpers.BasePlane"
4330: plane1 = BasePlane(doc, "XY")
4331: stepName = "doc.ProfileSets.Add"
4332: ps2 = doc.ProfileSets.Add()
4333: stepName = "ps2.Profiles.Add"
4334: profile3 = ps2.Profiles.Add(plane1)
4335: stepName = "profile3.Lines2d.AddBy2Points"
4336: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4337: stepName = "profile3.Lines2d.AddBy2Points"
4338: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4339: stepName = "profile3.Lines2d.AddBy2Points"
4340: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4341: stepName = "profile3.Lines2d.AddBy2Points"
4342: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4343: stepName = "profile3.Relations2d.AddKeypoint"
4344: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4345: stepName = "profile3.Relations2d.AddKeypoint"
4346: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4347: stepName = "profile3.Relations2d.AddKeypoint"
4348: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4349: stepName = "profile3.Relations2d.AddKeypoint"
4350: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4351: stepName = "profile3.Relations2d.AddFix"
4352: profile3.Relations2d.AddFix(line4)
4353: stepName = "profile3.Relations2d.AddFix"
4354: profile3.Relations2d.AddFix(line6)
4355: stepName = "profile3.Dimensions.Constraint"
4356: profile3.Dimensions.Constraint = False
4357: stepName = "profile3.Dimensions.AddLength"
4358: dimension8 = profile3.Dimensions.AddLength(line4)
4359: stepName = "profile3.Dimensions.AddLength"
4360: dimension9 = profile3.Dimensions.AddLength(line5)
4361: stepName = "profile3.End"
4362: validation10 = profile3.[End](12)
4363: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4364: stepName = "profile3.Visible"
4365: profile3.Visible = False
4366: stepName = "helpers.BodyVolume"
4367: volume11 = BodyVolume(doc)
4368: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4369: array36 = TypedArray("Profile", New Object() {profile3})
4370: model = doc.Models.AddFiniteExtrudedProtrusion(1, array36, PlaneSide(plane1, 2, 2), 0.01)
4371: stepName = "helpers.CheckFeature"
4372: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4373: stepName = "model.ExtrudedProtrusions.Item"
4374: feature12 = model.ExtrudedProtrusions.Item(1)
4375: stepName = "helpers.FaceAt"
4376: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
4377: stepName = "helpers.BodyVolume"
4378: volume15 = BodyVolume(doc)
4379: stepName = "model.Thinwalls.Add"
4380: array37 = TypedArray("Face", New Object() {face14})
4381: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.0015, array37)
4382: stepName = "helpers.CheckFeature"
4383: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P06b"
4385: stepName = "helpers.BasePlane"
4386: plane1 = BasePlane(doc, "XY")
4387: stepName = "doc.ProfileSets.Add"
4388: ps2 = doc.ProfileSets.Add()
4389: stepName = "ps2.Profiles.Add"
4390: profile3 = ps2.Profiles.Add(plane1)
4391: stepName = "profile3.Lines2d.AddBy2Points"
4392: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4393: stepName = "profile3.Lines2d.AddBy2Points"
4394: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4395: stepName = "profile3.Lines2d.AddBy2Points"
4396: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4397: stepName = "profile3.Lines2d.AddBy2Points"
4398: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4399: stepName = "profile3.Relations2d.AddKeypoint"
4400: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4401: stepName = "profile3.Relations2d.AddKeypoint"
4402: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4403: stepName = "profile3.Relations2d.AddKeypoint"
4404: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4405: stepName = "profile3.Relations2d.AddKeypoint"
4406: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4407: stepName = "profile3.Relations2d.AddFix"
4408: profile3.Relations2d.AddFix(line4)
4409: stepName = "profile3.Relations2d.AddFix"
4410: profile3.Relations2d.AddFix(line6)
4411: stepName = "profile3.Dimensions.Constraint"
4412: profile3.Dimensions.Constraint = False
4413: stepName = "profile3.Dimensions.AddLength"
4414: dimension8 = profile3.Dimensions.AddLength(line4)
4415: stepName = "profile3.Dimensions.AddLength"
4416: dimension9 = profile3.Dimensions.AddLength(line5)
4417: stepName = "profile3.End"
4418: validation10 = profile3.[End](12)
4419: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4420: stepName = "profile3.Visible"
4421: profile3.Visible = False
4422: stepName = "helpers.BodyVolume"
4423: volume11 = BodyVolume(doc)
4424: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4425: array38 = TypedArray("Profile", New Object() {profile3})
4426: model = doc.Models.AddFiniteExtrudedProtrusion(1, array38, PlaneSide(plane1, 2, 2), 0.01)
4427: stepName = "helpers.CheckFeature"
4428: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4429: stepName = "model.ExtrudedProtrusions.Item"
4430: feature12 = model.ExtrudedProtrusions.Item(1)
4431: stepName = "helpers.FaceAt"
4432: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
4433: stepName = "helpers.BodyVolume"
4434: volume15 = BodyVolume(doc)
4435: stepName = "model.Thinwalls.Add"
4436: array39 = TypedArray("Face", New Object() {face14})
4437: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.002, array39)
4438: stepName = "helpers.CheckFeature"
4439: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P07a"
4441: stepName = "helpers.BasePlane"
4442: plane1 = BasePlane(doc, "XY")
4443: stepName = "doc.ProfileSets.Add"
4444: ps2 = doc.ProfileSets.Add()
4445: stepName = "ps2.Profiles.Add"
4446: profile3 = ps2.Profiles.Add(plane1)
4447: stepName = "profile3.Lines2d.AddBy2Points"
4448: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
4449: stepName = "profile3.Lines2d.AddBy2Points"
4450: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
4451: stepName = "profile3.Lines2d.AddBy2Points"
4452: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
4453: stepName = "profile3.Lines2d.AddBy2Points"
4454: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4455: stepName = "profile3.Relations2d.AddKeypoint"
4456: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4457: stepName = "profile3.Relations2d.AddKeypoint"
4458: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4459: stepName = "profile3.Relations2d.AddKeypoint"
4460: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4461: stepName = "profile3.Relations2d.AddKeypoint"
4462: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4463: stepName = "profile3.Relations2d.AddFix"
4464: profile3.Relations2d.AddFix(line4)
4465: stepName = "profile3.Relations2d.AddFix"
4466: profile3.Relations2d.AddFix(line6)
4467: stepName = "profile3.Dimensions.Constraint"
4468: profile3.Dimensions.Constraint = False
4469: stepName = "profile3.Dimensions.AddLength"
4470: dimension8 = profile3.Dimensions.AddLength(line4)
4471: stepName = "profile3.Dimensions.AddLength"
4472: dimension9 = profile3.Dimensions.AddLength(line5)
4473: stepName = "profile3.End"
4474: validation10 = profile3.[End](12)
4475: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4476: stepName = "profile3.Visible"
4477: profile3.Visible = False
4478: stepName = "helpers.BodyVolume"
4479: volume11 = BodyVolume(doc)
4480: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4481: array40 = TypedArray("Profile", New Object() {profile3})
4482: model = doc.Models.AddFiniteExtrudedProtrusion(1, array40, PlaneSide(plane1, 2, 2), 0.005)
4483: stepName = "helpers.CheckFeature"
4484: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4485: stepName = "model.ExtrudedProtrusions.Item"
4486: feature12 = model.ExtrudedProtrusions.Item(1)
4487: stepName = "helpers.FaceAt"
4488: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
4489: stepName = "doc.RefPlanes.AddParallelByDistance"
4490: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4491: stepName = "doc.ProfileSets.Add"
4492: ps15 = doc.ProfileSets.Add()
4493: stepName = "ps15.Profiles.Add"
4494: profile16 = ps15.Profiles.Add(plane14)
4495: stepName = "profile16.Holes2d.Add"
4496: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
4497: stepName = "profile16.End"
4498: validation18 = profile16.[End](1)
4499: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
4500: stepName = "profile16.Visible"
4501: profile16.Visible = False
4502: stepName = "doc.HoleDataCollection.Add"
4503: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
4504: stepName = "helpers.BodyVolume"
4505: volume21 = BodyVolume(doc)
4506: stepName = "model.Holes.AddThroughAll"
4507: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
4508: stepName = "helpers.CheckFeature"
4509: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
4510: stepName = "helpers.BasePlane"
4511: plane22 = BasePlane(doc, "XY")
4512: stepName = "helpers.BodyVolume"
4513: volume24 = BodyVolume(doc)
4514: stepName = "model.Patterns.AddByRectangular"
4515: array41 = TypedArray("Hole", New Object() {hole20})
4516: pattern23 = model.Patterns.AddByRectangular(1, array41, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
4517: stepName = "helpers.CheckFeature"
4518: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P07b"
4520: stepName = "helpers.BasePlane"
4521: plane1 = BasePlane(doc, "XY")
4522: stepName = "doc.ProfileSets.Add"
4523: ps2 = doc.ProfileSets.Add()
4524: stepName = "ps2.Profiles.Add"
4525: profile3 = ps2.Profiles.Add(plane1)
4526: stepName = "profile3.Lines2d.AddBy2Points"
4527: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
4528: stepName = "profile3.Lines2d.AddBy2Points"
4529: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
4530: stepName = "profile3.Lines2d.AddBy2Points"
4531: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
4532: stepName = "profile3.Lines2d.AddBy2Points"
4533: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4534: stepName = "profile3.Relations2d.AddKeypoint"
4535: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4536: stepName = "profile3.Relations2d.AddKeypoint"
4537: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4538: stepName = "profile3.Relations2d.AddKeypoint"
4539: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4540: stepName = "profile3.Relations2d.AddKeypoint"
4541: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4542: stepName = "profile3.Relations2d.AddFix"
4543: profile3.Relations2d.AddFix(line4)
4544: stepName = "profile3.Relations2d.AddFix"
4545: profile3.Relations2d.AddFix(line6)
4546: stepName = "profile3.Dimensions.Constraint"
4547: profile3.Dimensions.Constraint = False
4548: stepName = "profile3.Dimensions.AddLength"
4549: dimension8 = profile3.Dimensions.AddLength(line4)
4550: stepName = "profile3.Dimensions.AddLength"
4551: dimension9 = profile3.Dimensions.AddLength(line5)
4552: stepName = "profile3.End"
4553: validation10 = profile3.[End](12)
4554: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4555: stepName = "profile3.Visible"
4556: profile3.Visible = False
4557: stepName = "helpers.BodyVolume"
4558: volume11 = BodyVolume(doc)
4559: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4560: array42 = TypedArray("Profile", New Object() {profile3})
4561: model = doc.Models.AddFiniteExtrudedProtrusion(1, array42, PlaneSide(plane1, 2, 2), 0.005)
4562: stepName = "helpers.CheckFeature"
4563: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4564: stepName = "model.ExtrudedProtrusions.Item"
4565: feature12 = model.ExtrudedProtrusions.Item(1)
4566: stepName = "helpers.FaceAt"
4567: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
4568: stepName = "doc.RefPlanes.AddParallelByDistance"
4569: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4570: stepName = "doc.ProfileSets.Add"
4571: ps15 = doc.ProfileSets.Add()
4572: stepName = "ps15.Profiles.Add"
4573: profile16 = ps15.Profiles.Add(plane14)
4574: stepName = "profile16.Holes2d.Add"
4575: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
4576: stepName = "profile16.End"
4577: validation18 = profile16.[End](1)
4578: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
4579: stepName = "profile16.Visible"
4580: profile16.Visible = False
4581: stepName = "doc.HoleDataCollection.Add"
4582: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
4583: stepName = "helpers.BodyVolume"
4584: volume21 = BodyVolume(doc)
4585: stepName = "model.Holes.AddThroughAll"
4586: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
4587: stepName = "helpers.CheckFeature"
4588: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
4589: stepName = "helpers.BasePlane"
4590: plane22 = BasePlane(doc, "XY")
4591: stepName = "helpers.BodyVolume"
4592: volume24 = BodyVolume(doc)
4593: stepName = "model.Patterns.AddByRectangular"
4594: array43 = TypedArray("Hole", New Object() {hole20})
4595: pattern23 = model.Patterns.AddByRectangular(1, array43, plane22, 4, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
4596: stepName = "helpers.CheckFeature"
4597: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P08a"
4599: stepName = "helpers.BasePlane"
4600: plane1 = BasePlane(doc, "XY")
4601: stepName = "doc.ProfileSets.Add"
4602: ps2 = doc.ProfileSets.Add()
4603: stepName = "ps2.Profiles.Add"
4604: profile3 = ps2.Profiles.Add(plane1)
4605: stepName = "profile3.Circles2d.AddByCenterRadius"
4606: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
4607: stepName = "profile3.Relations2d.AddFix"
4608: profile3.Relations2d.AddFix(circle4)
4609: stepName = "profile3.Dimensions.Constraint"
4610: profile3.Dimensions.Constraint = False
4611: stepName = "profile3.Dimensions.AddCircularDiameter"
4612: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
4613: stepName = "profile3.End"
4614: validation6 = profile3.[End](12)
4615: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
4616: stepName = "profile3.Visible"
4617: profile3.Visible = False
4618: stepName = "helpers.BodyVolume"
4619: volume7 = BodyVolume(doc)
4620: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4621: array44 = TypedArray("Profile", New Object() {profile3})
4622: model = doc.Models.AddFiniteExtrudedProtrusion(1, array44, PlaneSide(plane1, 2, 2), 0.005)
4623: stepName = "helpers.CheckFeature"
4624: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4625: stepName = "model.ExtrudedProtrusions.Item"
4626: feature8 = model.ExtrudedProtrusions.Item(1)
4627: stepName = "helpers.FaceAt"
4628: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
4629: stepName = "doc.RefPlanes.AddParallelByDistance"
4630: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4631: stepName = "doc.ProfileSets.Add"
4632: ps11 = doc.ProfileSets.Add()
4633: stepName = "ps11.Profiles.Add"
4634: profile12 = ps11.Profiles.Add(plane10)
4635: stepName = "profile12.Holes2d.Add"
4636: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
4637: stepName = "profile12.End"
4638: validation14 = profile12.[End](1)
4639: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
4640: stepName = "profile12.Visible"
4641: profile12.Visible = False
4642: stepName = "doc.HoleDataCollection.Add"
4643: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
4644: stepName = "helpers.BodyVolume"
4645: volume17 = BodyVolume(doc)
4646: stepName = "model.Holes.AddThroughAll"
4647: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
4648: stepName = "helpers.CheckFeature"
4649: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
4650: stepName = "helpers.BasePlane"
4651: plane18 = BasePlane(doc, "XY")
4652: stepName = "helpers.BodyVolume"
4653: volume20 = BodyVolume(doc)
4654: stepName = "model.Patterns.AddByCircular"
4655: array45 = TypedArray("Hole", New Object() {hole16})
4656: array46 = TypedArray("Double", New Object() {0, 0, 0})
4657: pattern19 = model.Patterns.AddByCircular(1, array45, plane18, 6, 1.0471975511965976, array46, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
4658: stepName = "helpers.CheckFeature"
4659: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P08b"
4661: stepName = "helpers.BasePlane"
4662: plane1 = BasePlane(doc, "XY")
4663: stepName = "doc.ProfileSets.Add"
4664: ps2 = doc.ProfileSets.Add()
4665: stepName = "ps2.Profiles.Add"
4666: profile3 = ps2.Profiles.Add(plane1)
4667: stepName = "profile3.Circles2d.AddByCenterRadius"
4668: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
4669: stepName = "profile3.Relations2d.AddFix"
4670: profile3.Relations2d.AddFix(circle4)
4671: stepName = "profile3.Dimensions.Constraint"
4672: profile3.Dimensions.Constraint = False
4673: stepName = "profile3.Dimensions.AddCircularDiameter"
4674: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
4675: stepName = "profile3.End"
4676: validation6 = profile3.[End](12)
4677: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
4678: stepName = "profile3.Visible"
4679: profile3.Visible = False
4680: stepName = "helpers.BodyVolume"
4681: volume7 = BodyVolume(doc)
4682: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4683: array47 = TypedArray("Profile", New Object() {profile3})
4684: model = doc.Models.AddFiniteExtrudedProtrusion(1, array47, PlaneSide(plane1, 2, 2), 0.005)
4685: stepName = "helpers.CheckFeature"
4686: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4687: stepName = "model.ExtrudedProtrusions.Item"
4688: feature8 = model.ExtrudedProtrusions.Item(1)
4689: stepName = "helpers.FaceAt"
4690: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
4691: stepName = "doc.RefPlanes.AddParallelByDistance"
4692: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4693: stepName = "doc.ProfileSets.Add"
4694: ps11 = doc.ProfileSets.Add()
4695: stepName = "ps11.Profiles.Add"
4696: profile12 = ps11.Profiles.Add(plane10)
4697: stepName = "profile12.Holes2d.Add"
4698: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
4699: stepName = "profile12.End"
4700: validation14 = profile12.[End](1)
4701: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
4702: stepName = "profile12.Visible"
4703: profile12.Visible = False
4704: stepName = "doc.HoleDataCollection.Add"
4705: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
4706: stepName = "helpers.BodyVolume"
4707: volume17 = BodyVolume(doc)
4708: stepName = "model.Holes.AddThroughAll"
4709: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
4710: stepName = "helpers.CheckFeature"
4711: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
4712: stepName = "helpers.BasePlane"
4713: plane18 = BasePlane(doc, "XY")
4714: stepName = "helpers.BodyVolume"
4715: volume20 = BodyVolume(doc)
4716: stepName = "model.Patterns.AddByCircular"
4717: array48 = TypedArray("Hole", New Object() {hole16})
4718: array49 = TypedArray("Double", New Object() {0, 0, 0})
4719: pattern19 = model.Patterns.AddByCircular(1, array48, plane18, 8, 0.7853981633974483, array49, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
4720: stepName = "helpers.CheckFeature"
4721: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P09a"
4723: stepName = "helpers.BasePlane"
4724: plane1 = BasePlane(doc, "XY")
4725: stepName = "doc.ProfileSets.Add"
4726: ps2 = doc.ProfileSets.Add()
4727: stepName = "ps2.Profiles.Add"
4728: profile3 = ps2.Profiles.Add(plane1)
4729: stepName = "profile3.Lines2d.AddBy2Points"
4730: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4731: stepName = "profile3.Lines2d.AddBy2Points"
4732: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4733: stepName = "profile3.Lines2d.AddBy2Points"
4734: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4735: stepName = "profile3.Lines2d.AddBy2Points"
4736: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4737: stepName = "profile3.Relations2d.AddKeypoint"
4738: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4739: stepName = "profile3.Relations2d.AddKeypoint"
4740: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4741: stepName = "profile3.Relations2d.AddKeypoint"
4742: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4743: stepName = "profile3.Relations2d.AddKeypoint"
4744: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4745: stepName = "profile3.Relations2d.AddFix"
4746: profile3.Relations2d.AddFix(line4)
4747: stepName = "profile3.Relations2d.AddFix"
4748: profile3.Relations2d.AddFix(line6)
4749: stepName = "profile3.Dimensions.Constraint"
4750: profile3.Dimensions.Constraint = False
4751: stepName = "profile3.Dimensions.AddLength"
4752: dimension8 = profile3.Dimensions.AddLength(line4)
4753: stepName = "profile3.Dimensions.AddLength"
4754: dimension9 = profile3.Dimensions.AddLength(line5)
4755: stepName = "profile3.End"
4756: validation10 = profile3.[End](12)
4757: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4758: stepName = "profile3.Visible"
4759: profile3.Visible = False
4760: stepName = "helpers.BodyVolume"
4761: volume11 = BodyVolume(doc)
4762: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4763: array50 = TypedArray("Profile", New Object() {profile3})
4764: model = doc.Models.AddFiniteExtrudedProtrusion(1, array50, PlaneSide(plane1, 2, 2), 0.01)
4765: stepName = "helpers.CheckFeature"
4766: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4767: stepName = "model.ExtrudedProtrusions.Item"
4768: feature12 = model.ExtrudedProtrusions.Item(1)
4769: stepName = "helpers.FaceAt"
4770: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
4771: stepName = "doc.RefPlanes.AddParallelByDistance"
4772: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4773: stepName = "doc.ProfileSets.Add"
4774: ps15 = doc.ProfileSets.Add()
4775: stepName = "ps15.Profiles.Add"
4776: profile16 = ps15.Profiles.Add(plane14)
4777: stepName = "profile16.Lines2d.AddBy2Points"
4778: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
4779: stepName = "profile16.Lines2d.AddBy2Points"
4780: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
4781: stepName = "profile16.Lines2d.AddBy2Points"
4782: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
4783: stepName = "profile16.Lines2d.AddBy2Points"
4784: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
4785: stepName = "profile16.Relations2d.AddKeypoint"
4786: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
4787: stepName = "profile16.Relations2d.AddKeypoint"
4788: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
4789: stepName = "profile16.Relations2d.AddKeypoint"
4790: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
4791: stepName = "profile16.Relations2d.AddKeypoint"
4792: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
4793: stepName = "profile16.Relations2d.AddFix"
4794: profile16.Relations2d.AddFix(line17)
4795: stepName = "profile16.Relations2d.AddFix"
4796: profile16.Relations2d.AddFix(line19)
4797: stepName = "profile16.Dimensions.Constraint"
4798: profile16.Dimensions.Constraint = False
4799: stepName = "profile16.Dimensions.AddLength"
4800: dimension21 = profile16.Dimensions.AddLength(line17)
4801: stepName = "profile16.Dimensions.AddLength"
4802: dimension22 = profile16.Dimensions.AddLength(line18)
4803: stepName = "profile16.End"
4804: validation23 = profile16.[End](1)
4805: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
4806: stepName = "profile16.Visible"
4807: profile16.Visible = False
4808: stepName = "helpers.BodyVolume"
4809: volume25 = BodyVolume(doc)
4810: stepName = "model.ExtrudedProtrusions.AddFinite"
4811: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
4812: stepName = "helpers.CheckFeature"
4813: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
4814: stepName = "helpers.BasePlane"
4815: plane26 = BasePlane(doc, "XZ")
4816: stepName = "helpers.BodyVolume"
4817: volume28 = BodyVolume(doc)
4818: stepName = "model.MirrorCopies.Add"
4819: array51 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
4820: mirror27 = model.MirrorCopies.Add(plane26, 1, array51)
4821: stepName = "helpers.CheckFeature"
4822: CheckFeature(doc, mirror27, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P09b"
4824: stepName = "helpers.BasePlane"
4825: plane1 = BasePlane(doc, "XY")
4826: stepName = "doc.ProfileSets.Add"
4827: ps2 = doc.ProfileSets.Add()
4828: stepName = "ps2.Profiles.Add"
4829: profile3 = ps2.Profiles.Add(plane1)
4830: stepName = "profile3.Lines2d.AddBy2Points"
4831: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4832: stepName = "profile3.Lines2d.AddBy2Points"
4833: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4834: stepName = "profile3.Lines2d.AddBy2Points"
4835: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4836: stepName = "profile3.Lines2d.AddBy2Points"
4837: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4838: stepName = "profile3.Relations2d.AddKeypoint"
4839: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4840: stepName = "profile3.Relations2d.AddKeypoint"
4841: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4842: stepName = "profile3.Relations2d.AddKeypoint"
4843: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4844: stepName = "profile3.Relations2d.AddKeypoint"
4845: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4846: stepName = "profile3.Relations2d.AddFix"
4847: profile3.Relations2d.AddFix(line4)
4848: stepName = "profile3.Relations2d.AddFix"
4849: profile3.Relations2d.AddFix(line6)
4850: stepName = "profile3.Dimensions.Constraint"
4851: profile3.Dimensions.Constraint = False
4852: stepName = "profile3.Dimensions.AddLength"
4853: dimension8 = profile3.Dimensions.AddLength(line4)
4854: stepName = "profile3.Dimensions.AddLength"
4855: dimension9 = profile3.Dimensions.AddLength(line5)
4856: stepName = "profile3.End"
4857: validation10 = profile3.[End](12)
4858: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4859: stepName = "profile3.Visible"
4860: profile3.Visible = False
4861: stepName = "helpers.BodyVolume"
4862: volume11 = BodyVolume(doc)
4863: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4864: array52 = TypedArray("Profile", New Object() {profile3})
4865: model = doc.Models.AddFiniteExtrudedProtrusion(1, array52, PlaneSide(plane1, 2, 2), 0.01)
4866: stepName = "helpers.CheckFeature"
4867: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4868: stepName = "model.ExtrudedProtrusions.Item"
4869: feature12 = model.ExtrudedProtrusions.Item(1)
4870: stepName = "helpers.FaceAt"
4871: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
4872: stepName = "doc.RefPlanes.AddParallelByDistance"
4873: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4874: stepName = "doc.ProfileSets.Add"
4875: ps15 = doc.ProfileSets.Add()
4876: stepName = "ps15.Profiles.Add"
4877: profile16 = ps15.Profiles.Add(plane14)
4878: stepName = "profile16.Lines2d.AddBy2Points"
4879: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1))
4880: stepName = "profile16.Lines2d.AddBy2Points"
4881: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1))
4882: stepName = "profile16.Lines2d.AddBy2Points"
4883: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1))
4884: stepName = "profile16.Lines2d.AddBy2Points"
4885: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1))
4886: stepName = "profile16.Relations2d.AddKeypoint"
4887: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
4888: stepName = "profile16.Relations2d.AddKeypoint"
4889: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
4890: stepName = "profile16.Relations2d.AddKeypoint"
4891: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
4892: stepName = "profile16.Relations2d.AddKeypoint"
4893: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
4894: stepName = "profile16.Relations2d.AddFix"
4895: profile16.Relations2d.AddFix(line17)
4896: stepName = "profile16.Relations2d.AddFix"
4897: profile16.Relations2d.AddFix(line19)
4898: stepName = "profile16.Dimensions.Constraint"
4899: profile16.Dimensions.Constraint = False
4900: stepName = "profile16.Dimensions.AddLength"
4901: dimension21 = profile16.Dimensions.AddLength(line17)
4902: stepName = "profile16.Dimensions.AddLength"
4903: dimension22 = profile16.Dimensions.AddLength(line18)
4904: stepName = "profile16.End"
4905: validation23 = profile16.[End](1)
4906: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
4907: stepName = "profile16.Visible"
4908: profile16.Visible = False
4909: stepName = "helpers.BodyVolume"
4910: volume25 = BodyVolume(doc)
4911: stepName = "model.ExtrudedProtrusions.AddFinite"
4912: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
4913: stepName = "helpers.CheckFeature"
4914: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
4915: stepName = "helpers.BasePlane"
4916: plane26 = BasePlane(doc, "XZ")
4917: stepName = "helpers.BodyVolume"
4918: volume28 = BodyVolume(doc)
4919: stepName = "model.MirrorCopies.Add"
4920: array53 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
4921: mirror27 = model.MirrorCopies.Add(plane26, 1, array53)
4922: stepName = "helpers.CheckFeature"
4923: CheckFeature(doc, mirror27, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P10a"
4925: stepName = "helpers.BasePlane"
4926: plane1 = BasePlane(doc, "XY")
4927: stepName = "doc.ProfileSets.Add"
4928: ps2 = doc.ProfileSets.Add()
4929: stepName = "ps2.Profiles.Add"
4930: profile3 = ps2.Profiles.Add(plane1)
4931: stepName = "profile3.Lines2d.AddBy2Points"
4932: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
4933: stepName = "profile3.Dimensions.Constraint"
4934: profile3.Dimensions.Constraint = False
4935: stepName = "profile3.Dimensions.AddLength"
4936: dimension5 = profile3.Dimensions.AddLength(line4)
4937: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
4938: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
4939: stepName = "profile3.Dimensions.Constraint"
4940: profile3.Dimensions.Constraint = False
4941: stepName = "profile3.Dimensions.AddCircularDiameter"
4942: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
4943: stepName = "profile3.Lines2d.AddBy2Points"
4944: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
4945: stepName = "profile3.Dimensions.Constraint"
4946: profile3.Dimensions.Constraint = False
4947: stepName = "profile3.Dimensions.AddLength"
4948: dimension9 = profile3.Dimensions.AddLength(line8)
4949: stepName = "profile3.Relations2d.AddKeypoint"
4950: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
4951: stepName = "profile3.Relations2d.AddKeypoint"
4952: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
4953: stepName = "profile3.Relations2d.AddFix"
4954: profile3.Relations2d.AddFix(line4)
4955: stepName = "profile3.End"
4956: validation10 = profile3.[End](12)
4957: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4958: stepName = "profile3.Visible"
4959: profile3.Visible = False
4960: stepName = "helpers.BasePlane"
4961: plane11 = BasePlane(doc, "YZ")
4962: stepName = "doc.ProfileSets.Add"
4963: ps12 = doc.ProfileSets.Add()
4964: stepName = "ps12.Profiles.Add"
4965: profile13 = ps12.Profiles.Add(plane11)
4966: stepName = "profile13.Circles2d.AddByCenterRadius"
4967: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.002)
4968: stepName = "profile13.Relations2d.AddFix"
4969: profile13.Relations2d.AddFix(circle14)
4970: stepName = "profile13.Dimensions.Constraint"
4971: profile13.Dimensions.Constraint = False
4972: stepName = "profile13.Dimensions.AddCircularDiameter"
4973: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
4974: stepName = "profile13.End"
4975: validation16 = profile13.[End](1)
4976: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
4977: stepName = "profile13.Visible"
4978: profile13.Visible = False
4979: stepName = "helpers.BodyVolume"
4980: volume17 = BodyVolume(doc)
4981: stepName = "doc.Models.AddSweptProtrusion"
4982: array54 = TypedArray("Profile", New Object() {profile3})
4983: array55 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
4984: array56 = TypedArray("Profile", New Object() {profile13})
4985: array57 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
4986: array58 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
4987: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array54, array55, 1, array56, array57, array58, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
4988: stepName = "helpers.CheckFeature"
4989: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
4990: stepName = "model.SweptProtrusions.Item"
4991: feature18 = model.SweptProtrusions.Item(1)
            Case "P10b"
4993: stepName = "helpers.BasePlane"
4994: plane1 = BasePlane(doc, "XY")
4995: stepName = "doc.ProfileSets.Add"
4996: ps2 = doc.ProfileSets.Add()
4997: stepName = "ps2.Profiles.Add"
4998: profile3 = ps2.Profiles.Add(plane1)
4999: stepName = "profile3.Lines2d.AddBy2Points"
5000: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
5001: stepName = "profile3.Dimensions.Constraint"
5002: profile3.Dimensions.Constraint = False
5003: stepName = "profile3.Dimensions.AddLength"
5004: dimension5 = profile3.Dimensions.AddLength(line4)
5005: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
5006: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
5007: stepName = "profile3.Dimensions.Constraint"
5008: profile3.Dimensions.Constraint = False
5009: stepName = "profile3.Dimensions.AddCircularDiameter"
5010: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
5011: stepName = "profile3.Lines2d.AddBy2Points"
5012: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
5013: stepName = "profile3.Dimensions.Constraint"
5014: profile3.Dimensions.Constraint = False
5015: stepName = "profile3.Dimensions.AddLength"
5016: dimension9 = profile3.Dimensions.AddLength(line8)
5017: stepName = "profile3.Relations2d.AddKeypoint"
5018: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
5019: stepName = "profile3.Relations2d.AddKeypoint"
5020: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
5021: stepName = "profile3.Relations2d.AddFix"
5022: profile3.Relations2d.AddFix(line4)
5023: stepName = "profile3.End"
5024: validation10 = profile3.[End](12)
5025: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5026: stepName = "profile3.Visible"
5027: profile3.Visible = False
5028: stepName = "helpers.BasePlane"
5029: plane11 = BasePlane(doc, "YZ")
5030: stepName = "doc.ProfileSets.Add"
5031: ps12 = doc.ProfileSets.Add()
5032: stepName = "ps12.Profiles.Add"
5033: profile13 = ps12.Profiles.Add(plane11)
5034: stepName = "profile13.Circles2d.AddByCenterRadius"
5035: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.0025)
5036: stepName = "profile13.Relations2d.AddFix"
5037: profile13.Relations2d.AddFix(circle14)
5038: stepName = "profile13.Dimensions.Constraint"
5039: profile13.Dimensions.Constraint = False
5040: stepName = "profile13.Dimensions.AddCircularDiameter"
5041: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
5042: stepName = "profile13.End"
5043: validation16 = profile13.[End](1)
5044: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
5045: stepName = "profile13.Visible"
5046: profile13.Visible = False
5047: stepName = "helpers.BodyVolume"
5048: volume17 = BodyVolume(doc)
5049: stepName = "doc.Models.AddSweptProtrusion"
5050: array59 = TypedArray("Profile", New Object() {profile3})
5051: array60 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
5052: array61 = TypedArray("Profile", New Object() {profile13})
5053: array62 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
5054: array63 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
5055: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array59, array60, 1, array61, array62, array63, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
5056: stepName = "helpers.CheckFeature"
5057: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
5058: stepName = "model.SweptProtrusions.Item"
5059: feature18 = model.SweptProtrusions.Item(1)
            Case "P11a"
5061: stepName = "helpers.BasePlane"
5062: plane1 = BasePlane(doc, "XY")
5063: stepName = "doc.ProfileSets.Add"
5064: ps2 = doc.ProfileSets.Add()
5065: stepName = "ps2.Profiles.Add"
5066: profile3 = ps2.Profiles.Add(plane1)
5067: stepName = "profile3.Lines2d.AddBy2Points"
5068: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
5069: stepName = "profile3.Lines2d.AddBy2Points"
5070: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
5071: stepName = "profile3.Lines2d.AddBy2Points"
5072: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
5073: stepName = "profile3.Lines2d.AddBy2Points"
5074: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
5075: stepName = "profile3.Relations2d.AddKeypoint"
5076: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5077: stepName = "profile3.Relations2d.AddKeypoint"
5078: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5079: stepName = "profile3.Relations2d.AddKeypoint"
5080: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5081: stepName = "profile3.Relations2d.AddKeypoint"
5082: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5083: stepName = "profile3.Relations2d.AddFix"
5084: profile3.Relations2d.AddFix(line4)
5085: stepName = "profile3.Relations2d.AddFix"
5086: profile3.Relations2d.AddFix(line6)
5087: stepName = "profile3.Dimensions.Constraint"
5088: profile3.Dimensions.Constraint = False
5089: stepName = "profile3.Dimensions.AddLength"
5090: dimension8 = profile3.Dimensions.AddLength(line4)
5091: stepName = "profile3.Dimensions.AddLength"
5092: dimension9 = profile3.Dimensions.AddLength(line5)
5093: stepName = "profile3.End"
5094: validation10 = profile3.[End](1)
5095: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5096: stepName = "profile3.Visible"
5097: profile3.Visible = False
5098: stepName = "helpers.BasePlane"
5099: plane11 = BasePlane(doc, "XY")
5100: stepName = "doc.RefPlanes.AddParallelByDistance"
5101: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 2, 2))
5102: stepName = "doc.ProfileSets.Add"
5103: ps13 = doc.ProfileSets.Add()
5104: stepName = "ps13.Profiles.Add"
5105: profile14 = ps13.Profiles.Add(plane12)
5106: stepName = "profile14.Circles2d.AddByCenterRadius"
5107: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.03, 0), Coordinate(profile14, 0.0, 0.0, 0.03, 1), 0.005)
5108: stepName = "profile14.Relations2d.AddFix"
5109: profile14.Relations2d.AddFix(circle15)
5110: stepName = "profile14.Dimensions.Constraint"
5111: profile14.Dimensions.Constraint = False
5112: stepName = "profile14.Dimensions.AddCircularDiameter"
5113: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
5114: stepName = "profile14.End"
5115: validation17 = profile14.[End](1)
5116: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
5117: stepName = "profile14.Visible"
5118: profile14.Visible = False
5119: stepName = "helpers.ValidateLoftSections"
5120: array64 = TypedArray("Profile", New Object() {profile3, profile14})
5121: array65 = TypedArray("Object", New Object() {plane1, plane12})
5122: ValidateLoftSections(array64, array65)
5123: stepName = "helpers.BodyVolume"
5124: volume18 = BodyVolume(doc)
5125: stepName = "doc.Models.AddLoftedProtrusion"
5126: array66 = TypedArray("Profile", New Object() {profile3, profile14})
5127: array67 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
5128: array68 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1)}), TypedArray("Double", New Object() {0, 0})})
5129: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array66, array67, array68, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
5130: stepName = "helpers.CheckFeature"
5131: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
5132: stepName = "model.LoftedProtrusions.Item"
5133: feature19 = model.LoftedProtrusions.Item(1)
            Case "P11b"
5135: stepName = "helpers.BasePlane"
5136: plane1 = BasePlane(doc, "XY")
5137: stepName = "doc.ProfileSets.Add"
5138: ps2 = doc.ProfileSets.Add()
5139: stepName = "ps2.Profiles.Add"
5140: profile3 = ps2.Profiles.Add(plane1)
5141: stepName = "profile3.Lines2d.AddBy2Points"
5142: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
5143: stepName = "profile3.Lines2d.AddBy2Points"
5144: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
5145: stepName = "profile3.Lines2d.AddBy2Points"
5146: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
5147: stepName = "profile3.Lines2d.AddBy2Points"
5148: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
5149: stepName = "profile3.Relations2d.AddKeypoint"
5150: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5151: stepName = "profile3.Relations2d.AddKeypoint"
5152: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5153: stepName = "profile3.Relations2d.AddKeypoint"
5154: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5155: stepName = "profile3.Relations2d.AddKeypoint"
5156: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5157: stepName = "profile3.Relations2d.AddFix"
5158: profile3.Relations2d.AddFix(line4)
5159: stepName = "profile3.Relations2d.AddFix"
5160: profile3.Relations2d.AddFix(line6)
5161: stepName = "profile3.Dimensions.Constraint"
5162: profile3.Dimensions.Constraint = False
5163: stepName = "profile3.Dimensions.AddLength"
5164: dimension8 = profile3.Dimensions.AddLength(line4)
5165: stepName = "profile3.Dimensions.AddLength"
5166: dimension9 = profile3.Dimensions.AddLength(line5)
5167: stepName = "profile3.End"
5168: validation10 = profile3.[End](1)
5169: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5170: stepName = "profile3.Visible"
5171: profile3.Visible = False
5172: stepName = "helpers.BasePlane"
5173: plane11 = BasePlane(doc, "XY")
5174: stepName = "doc.RefPlanes.AddParallelByDistance"
5175: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.04, PlaneSide(plane11, 2, 2))
5176: stepName = "doc.ProfileSets.Add"
5177: ps13 = doc.ProfileSets.Add()
5178: stepName = "ps13.Profiles.Add"
5179: profile14 = ps13.Profiles.Add(plane12)
5180: stepName = "profile14.Circles2d.AddByCenterRadius"
5181: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.04, 0), Coordinate(profile14, 0.0, 0.0, 0.04, 1), 0.005)
5182: stepName = "profile14.Relations2d.AddFix"
5183: profile14.Relations2d.AddFix(circle15)
5184: stepName = "profile14.Dimensions.Constraint"
5185: profile14.Dimensions.Constraint = False
5186: stepName = "profile14.Dimensions.AddCircularDiameter"
5187: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
5188: stepName = "profile14.End"
5189: validation17 = profile14.[End](1)
5190: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
5191: stepName = "profile14.Visible"
5192: profile14.Visible = False
5193: stepName = "helpers.ValidateLoftSections"
5194: array69 = TypedArray("Profile", New Object() {profile3, profile14})
5195: array70 = TypedArray("Object", New Object() {plane1, plane12})
5196: ValidateLoftSections(array69, array70)
5197: stepName = "helpers.BodyVolume"
5198: volume18 = BodyVolume(doc)
5199: stepName = "doc.Models.AddLoftedProtrusion"
5200: array71 = TypedArray("Profile", New Object() {profile3, profile14})
5201: array72 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
5202: array73 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1)}), TypedArray("Double", New Object() {0, 0})})
5203: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array71, array72, array73, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
5204: stepName = "helpers.CheckFeature"
5205: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
5206: stepName = "model.LoftedProtrusions.Item"
5207: feature19 = model.LoftedProtrusions.Item(1)
            Case "P12a"
5209: stepName = "helpers.ParametricPlate"
5210: model = ParametricPlate(doc, "plate_w", 20, 30, 10, "plate_w/2")
5211: stepName = "helpers.CheckFeature"
5212: CheckFeature(doc, model, 0.0, "add", "parametric plate", True)
            Case "P12b"
5214: stepName = "helpers.ParametricPlate"
5215: model = ParametricPlate(doc, "plate_w", 25, 30, 12.5, "plate_w/2")
5216: stepName = "helpers.CheckFeature"
5217: CheckFeature(doc, model, 0.0, "add", "parametric plate", True)
            Case "P13a"
5219: stepName = "helpers.BasePlane"
5220: plane1 = BasePlane(doc, "XY")
5221: stepName = "doc.RefPlanes.AddParallelByDistance"
5222: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.015, PlaneSide(plane1, 2, 2))
5223: stepName = "doc.ProfileSets.Add"
5224: ps3 = doc.ProfileSets.Add()
5225: stepName = "ps3.Profiles.Add"
5226: profile4 = ps3.Profiles.Add(plane2)
5227: stepName = "profile4.Circles2d.AddByCenterRadius"
5228: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.015, 0), Coordinate(profile4, 0.0, 0.0, 0.015, 1), 0.005)
5229: stepName = "profile4.Relations2d.AddFix"
5230: profile4.Relations2d.AddFix(circle5)
5231: stepName = "profile4.Dimensions.Constraint"
5232: profile4.Dimensions.Constraint = False
5233: stepName = "profile4.Dimensions.AddCircularDiameter"
5234: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
5235: stepName = "profile4.End"
5236: validation7 = profile4.[End](12)
5237: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
5238: stepName = "profile4.Visible"
5239: profile4.Visible = False
5240: stepName = "helpers.BodyVolume"
5241: volume8 = BodyVolume(doc)
5242: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5243: array74 = TypedArray("Profile", New Object() {profile4})
5244: model = doc.Models.AddFiniteExtrudedProtrusion(1, array74, PlaneSide(plane2, 2, 2), 0.005)
5245: stepName = "helpers.CheckFeature"
5246: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5247: stepName = "model.ExtrudedProtrusions.Item"
5248: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P13b"
5250: stepName = "helpers.BasePlane"
5251: plane1 = BasePlane(doc, "XY")
5252: stepName = "doc.RefPlanes.AddParallelByDistance"
5253: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.02, PlaneSide(plane1, 2, 2))
5254: stepName = "doc.ProfileSets.Add"
5255: ps3 = doc.ProfileSets.Add()
5256: stepName = "ps3.Profiles.Add"
5257: profile4 = ps3.Profiles.Add(plane2)
5258: stepName = "profile4.Circles2d.AddByCenterRadius"
5259: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.02, 0), Coordinate(profile4, 0.0, 0.0, 0.02, 1), 0.005)
5260: stepName = "profile4.Relations2d.AddFix"
5261: profile4.Relations2d.AddFix(circle5)
5262: stepName = "profile4.Dimensions.Constraint"
5263: profile4.Dimensions.Constraint = False
5264: stepName = "profile4.Dimensions.AddCircularDiameter"
5265: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
5266: stepName = "profile4.End"
5267: validation7 = profile4.[End](12)
5268: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
5269: stepName = "profile4.Visible"
5270: profile4.Visible = False
5271: stepName = "helpers.BodyVolume"
5272: volume8 = BodyVolume(doc)
5273: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5274: array75 = TypedArray("Profile", New Object() {profile4})
5275: model = doc.Models.AddFiniteExtrudedProtrusion(1, array75, PlaneSide(plane2, 2, 2), 0.005)
5276: stepName = "helpers.CheckFeature"
5277: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5278: stepName = "model.ExtrudedProtrusions.Item"
5279: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P14a"
5281: stepName = "helpers.Path3D"
5282: array76 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 0.02, 0.0, 0.0, 0.02, 0.02, 0.01})
5283: path1 = Path3D(doc, array76)
5284: stepName = "helpers.BasePlane"
5285: plane2 = BasePlane(doc, "YZ")
5286: stepName = "doc.ProfileSets.Add"
5287: ps3 = doc.ProfileSets.Add()
5288: stepName = "ps3.Profiles.Add"
5289: profile4 = ps3.Profiles.Add(plane2)
5290: stepName = "profile4.Circles2d.AddByCenterRadius"
5291: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.0, 0), Coordinate(profile4, 0.0, 0.0, 0.0, 1), 0.0015)
5292: stepName = "profile4.Relations2d.AddFix"
5293: profile4.Relations2d.AddFix(circle5)
5294: stepName = "profile4.Dimensions.Constraint"
5295: profile4.Dimensions.Constraint = False
5296: stepName = "profile4.Dimensions.AddCircularDiameter"
5297: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
5298: stepName = "profile4.End"
5299: validation7 = profile4.[End](1)
5300: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
5301: stepName = "profile4.Visible"
5302: profile4.Visible = False
5303: stepName = "helpers.BodyVolume"
5304: volume8 = BodyVolume(doc)
5305: stepName = "helpers.Sweep3D"
5306: model = Sweep3D(doc, path1, profile4)
5307: stepName = "helpers.CheckFeature"
5308: CheckFeature(doc, model, volume8, "add", "doc.Models.AddSweptProtrusion", True)
5309: stepName = "model.SweptProtrusions.Item"
5310: feature9 = model.SweptProtrusions.Item(1)
            Case "P14b"
5312: stepName = "helpers.Path3D"
5313: array77 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 0.02, 0.0, 0.0, 0.02, 0.02, 0.015})
5314: path1 = Path3D(doc, array77)
5315: stepName = "helpers.BasePlane"
5316: plane2 = BasePlane(doc, "YZ")
5317: stepName = "doc.ProfileSets.Add"
5318: ps3 = doc.ProfileSets.Add()
5319: stepName = "ps3.Profiles.Add"
5320: profile4 = ps3.Profiles.Add(plane2)
5321: stepName = "profile4.Circles2d.AddByCenterRadius"
5322: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.0, 0), Coordinate(profile4, 0.0, 0.0, 0.0, 1), 0.0015)
5323: stepName = "profile4.Relations2d.AddFix"
5324: profile4.Relations2d.AddFix(circle5)
5325: stepName = "profile4.Dimensions.Constraint"
5326: profile4.Dimensions.Constraint = False
5327: stepName = "profile4.Dimensions.AddCircularDiameter"
5328: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
5329: stepName = "profile4.End"
5330: validation7 = profile4.[End](1)
5331: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
5332: stepName = "profile4.Visible"
5333: profile4.Visible = False
5334: stepName = "helpers.BodyVolume"
5335: volume8 = BodyVolume(doc)
5336: stepName = "helpers.Sweep3D"
5337: model = Sweep3D(doc, path1, profile4)
5338: stepName = "helpers.CheckFeature"
5339: CheckFeature(doc, model, volume8, "add", "doc.Models.AddSweptProtrusion", True)
5340: stepName = "model.SweptProtrusions.Item"
5341: feature9 = model.SweptProtrusions.Item(1)
            Case "P15a"
5343: stepName = "helpers.BasePlane"
5344: plane1 = BasePlane(doc, "XY")
5345: stepName = "doc.ProfileSets.Add"
5346: ps2 = doc.ProfileSets.Add()
5347: stepName = "ps2.Profiles.Add"
5348: profile3 = ps2.Profiles.Add(plane1)
5349: stepName = "profile3.Lines2d.AddBy2Points"
5350: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
5351: stepName = "profile3.Lines2d.AddBy2Points"
5352: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
5353: stepName = "profile3.Lines2d.AddBy2Points"
5354: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
5355: stepName = "profile3.Lines2d.AddBy2Points"
5356: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
5357: stepName = "profile3.Relations2d.AddKeypoint"
5358: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5359: stepName = "profile3.Relations2d.AddKeypoint"
5360: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5361: stepName = "profile3.Relations2d.AddKeypoint"
5362: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5363: stepName = "profile3.Relations2d.AddKeypoint"
5364: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5365: stepName = "profile3.Relations2d.AddFix"
5366: profile3.Relations2d.AddFix(line4)
5367: stepName = "profile3.Relations2d.AddFix"
5368: profile3.Relations2d.AddFix(line6)
5369: stepName = "profile3.Dimensions.Constraint"
5370: profile3.Dimensions.Constraint = False
5371: stepName = "profile3.Dimensions.AddLength"
5372: dimension8 = profile3.Dimensions.AddLength(line4)
5373: stepName = "profile3.Dimensions.AddLength"
5374: dimension9 = profile3.Dimensions.AddLength(line5)
5375: stepName = "profile3.End"
5376: validation10 = profile3.[End](12)
5377: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5378: stepName = "profile3.Visible"
5379: profile3.Visible = False
5380: stepName = "helpers.BodyVolume"
5381: volume11 = BodyVolume(doc)
5382: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5383: array78 = TypedArray("Profile", New Object() {profile3})
5384: model = doc.Models.AddFiniteExtrudedProtrusion(1, array78, PlaneSide(plane1, 2, 2), 0.01)
5385: stepName = "helpers.CheckFeature"
5386: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5387: stepName = "model.ExtrudedProtrusions.Item"
5388: feature12 = model.ExtrudedProtrusions.Item(1)
5389: stepName = "helpers.ApplyAppearance"
5390: ApplyAppearance(doc, model, "red", "model")
            Case "P15b"
5392: stepName = "helpers.BasePlane"
5393: plane1 = BasePlane(doc, "XY")
5394: stepName = "doc.ProfileSets.Add"
5395: ps2 = doc.ProfileSets.Add()
5396: stepName = "ps2.Profiles.Add"
5397: profile3 = ps2.Profiles.Add(plane1)
5398: stepName = "profile3.Lines2d.AddBy2Points"
5399: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
5400: stepName = "profile3.Lines2d.AddBy2Points"
5401: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
5402: stepName = "profile3.Lines2d.AddBy2Points"
5403: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
5404: stepName = "profile3.Lines2d.AddBy2Points"
5405: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
5406: stepName = "profile3.Relations2d.AddKeypoint"
5407: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5408: stepName = "profile3.Relations2d.AddKeypoint"
5409: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5410: stepName = "profile3.Relations2d.AddKeypoint"
5411: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5412: stepName = "profile3.Relations2d.AddKeypoint"
5413: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5414: stepName = "profile3.Relations2d.AddFix"
5415: profile3.Relations2d.AddFix(line4)
5416: stepName = "profile3.Relations2d.AddFix"
5417: profile3.Relations2d.AddFix(line6)
5418: stepName = "profile3.Dimensions.Constraint"
5419: profile3.Dimensions.Constraint = False
5420: stepName = "profile3.Dimensions.AddLength"
5421: dimension8 = profile3.Dimensions.AddLength(line4)
5422: stepName = "profile3.Dimensions.AddLength"
5423: dimension9 = profile3.Dimensions.AddLength(line5)
5424: stepName = "profile3.End"
5425: validation10 = profile3.[End](12)
5426: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5427: stepName = "profile3.Visible"
5428: profile3.Visible = False
5429: stepName = "helpers.BodyVolume"
5430: volume11 = BodyVolume(doc)
5431: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5432: array79 = TypedArray("Profile", New Object() {profile3})
5433: model = doc.Models.AddFiniteExtrudedProtrusion(1, array79, PlaneSide(plane1, 2, 2), 0.01)
5434: stepName = "helpers.CheckFeature"
5435: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5436: stepName = "model.ExtrudedProtrusions.Item"
5437: feature12 = model.ExtrudedProtrusions.Item(1)
5438: stepName = "helpers.ApplyAppearance"
5439: ApplyAppearance(doc, model, "red", "model")
5440: stepName = "helpers.ApplyAppearance"
5441: ApplyAppearance(doc, model, "red", "model")
5442: stepName = "helpers.FaceAt"
5443: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
5444: stepName = "helpers.ApplyAppearance"
5445: ApplyAppearance(doc, face13, "blue", "face")
            Case "P16a"
5447: stepName = "helpers.BasePlane"
5448: plane1 = BasePlane(doc, "XY")
5449: stepName = "doc.ProfileSets.Add"
5450: ps2 = doc.ProfileSets.Add()
5451: stepName = "ps2.Profiles.Add"
5452: profile3 = ps2.Profiles.Add(plane1)
5453: stepName = "profile3.Circles2d.AddByCenterRadius"
5454: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
5455: stepName = "profile3.Relations2d.AddFix"
5456: profile3.Relations2d.AddFix(circle4)
5457: stepName = "profile3.Dimensions.Constraint"
5458: profile3.Dimensions.Constraint = False
5459: stepName = "profile3.Dimensions.AddCircularDiameter"
5460: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
5461: stepName = "profile3.End"
5462: validation6 = profile3.[End](12)
5463: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
5464: stepName = "profile3.Visible"
5465: profile3.Visible = False
5466: stepName = "helpers.BodyVolume"
5467: volume7 = BodyVolume(doc)
5468: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
5469: array80 = TypedArray("Profile", New Object() {profile3})
5470: model = doc.Models.AddFiniteExtrudedProtrusion(1, array80, PlaneSide(plane1, 2, 2), 0.02)
5471: stepName = "helpers.CheckFeature"
5472: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
5473: stepName = "model.ExtrudedProtrusions.Item"
5474: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "S01a"
5476: stepName = "helpers.BasePlane"
5477: plane1 = BasePlane(doc, "XY")
5478: stepName = "doc.ProfileSets.Add"
5479: ps2 = doc.ProfileSets.Add()
5480: stepName = "ps2.Profiles.Add"
5481: profile3 = ps2.Profiles.Add(plane1)
5482: stepName = "profile3.Lines2d.AddBy2Points"
5483: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5484: stepName = "profile3.Lines2d.AddBy2Points"
5485: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5486: stepName = "profile3.Lines2d.AddBy2Points"
5487: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5488: stepName = "profile3.Lines2d.AddBy2Points"
5489: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5490: stepName = "profile3.Relations2d.AddKeypoint"
5491: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5492: stepName = "profile3.Relations2d.AddKeypoint"
5493: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5494: stepName = "profile3.Relations2d.AddKeypoint"
5495: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5496: stepName = "profile3.Relations2d.AddKeypoint"
5497: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5498: stepName = "profile3.Relations2d.AddFix"
5499: profile3.Relations2d.AddFix(line4)
5500: stepName = "profile3.Relations2d.AddFix"
5501: profile3.Relations2d.AddFix(line6)
5502: stepName = "profile3.Dimensions.Constraint"
5503: profile3.Dimensions.Constraint = False
5504: stepName = "profile3.Dimensions.AddLength"
5505: dimension8 = profile3.Dimensions.AddLength(line4)
5506: stepName = "profile3.Dimensions.AddLength"
5507: dimension9 = profile3.Dimensions.AddLength(line5)
5508: stepName = "profile3.End"
5509: validation10 = profile3.[End](12)
5510: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5511: stepName = "profile3.Visible"
5512: profile3.Visible = False
5513: stepName = "doc.SetGlobalParameter"
5514: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5515: stepName = "doc.SetGlobalParameter"
5516: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5517: stepName = "doc.SetGlobalParameter"
5518: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5519: stepName = "helpers.BodyVolume"
5520: volume11 = BodyVolume(doc)
5521: stepName = "doc.Models.AddBaseTab"
5522: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5523: stepName = "helpers.CheckFeature"
5524: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
            Case "S01b"
5526: stepName = "helpers.BasePlane"
5527: plane1 = BasePlane(doc, "XY")
5528: stepName = "doc.ProfileSets.Add"
5529: ps2 = doc.ProfileSets.Add()
5530: stepName = "ps2.Profiles.Add"
5531: profile3 = ps2.Profiles.Add(plane1)
5532: stepName = "profile3.Lines2d.AddBy2Points"
5533: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5534: stepName = "profile3.Lines2d.AddBy2Points"
5535: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5536: stepName = "profile3.Lines2d.AddBy2Points"
5537: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5538: stepName = "profile3.Lines2d.AddBy2Points"
5539: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5540: stepName = "profile3.Relations2d.AddKeypoint"
5541: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5542: stepName = "profile3.Relations2d.AddKeypoint"
5543: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5544: stepName = "profile3.Relations2d.AddKeypoint"
5545: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5546: stepName = "profile3.Relations2d.AddKeypoint"
5547: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5548: stepName = "profile3.Relations2d.AddFix"
5549: profile3.Relations2d.AddFix(line4)
5550: stepName = "profile3.Relations2d.AddFix"
5551: profile3.Relations2d.AddFix(line6)
5552: stepName = "profile3.Dimensions.Constraint"
5553: profile3.Dimensions.Constraint = False
5554: stepName = "profile3.Dimensions.AddLength"
5555: dimension8 = profile3.Dimensions.AddLength(line4)
5556: stepName = "profile3.Dimensions.AddLength"
5557: dimension9 = profile3.Dimensions.AddLength(line5)
5558: stepName = "profile3.End"
5559: validation10 = profile3.[End](12)
5560: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5561: stepName = "profile3.Visible"
5562: profile3.Visible = False
5563: stepName = "doc.SetGlobalParameter"
5564: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.0025)
5565: stepName = "doc.SetGlobalParameter"
5566: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5567: stepName = "doc.SetGlobalParameter"
5568: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5569: stepName = "helpers.BodyVolume"
5570: volume11 = BodyVolume(doc)
5571: stepName = "doc.Models.AddBaseTab"
5572: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5573: stepName = "helpers.CheckFeature"
5574: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
            Case "S02a"
5576: stepName = "helpers.BasePlane"
5577: plane1 = BasePlane(doc, "XY")
5578: stepName = "doc.ProfileSets.Add"
5579: ps2 = doc.ProfileSets.Add()
5580: stepName = "ps2.Profiles.Add"
5581: profile3 = ps2.Profiles.Add(plane1)
5582: stepName = "profile3.Lines2d.AddBy2Points"
5583: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5584: stepName = "profile3.Lines2d.AddBy2Points"
5585: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5586: stepName = "profile3.Lines2d.AddBy2Points"
5587: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5588: stepName = "profile3.Lines2d.AddBy2Points"
5589: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5590: stepName = "profile3.Relations2d.AddKeypoint"
5591: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5592: stepName = "profile3.Relations2d.AddKeypoint"
5593: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5594: stepName = "profile3.Relations2d.AddKeypoint"
5595: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5596: stepName = "profile3.Relations2d.AddKeypoint"
5597: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5598: stepName = "profile3.Relations2d.AddFix"
5599: profile3.Relations2d.AddFix(line4)
5600: stepName = "profile3.Relations2d.AddFix"
5601: profile3.Relations2d.AddFix(line6)
5602: stepName = "profile3.Dimensions.Constraint"
5603: profile3.Dimensions.Constraint = False
5604: stepName = "profile3.Dimensions.AddLength"
5605: dimension8 = profile3.Dimensions.AddLength(line4)
5606: stepName = "profile3.Dimensions.AddLength"
5607: dimension9 = profile3.Dimensions.AddLength(line5)
5608: stepName = "profile3.End"
5609: validation10 = profile3.[End](12)
5610: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5611: stepName = "profile3.Visible"
5612: profile3.Visible = False
5613: stepName = "doc.SetGlobalParameter"
5614: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5615: stepName = "doc.SetGlobalParameter"
5616: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5617: stepName = "doc.SetGlobalParameter"
5618: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5619: stepName = "helpers.BodyVolume"
5620: volume11 = BodyVolume(doc)
5621: stepName = "doc.Models.AddBaseTab"
5622: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5623: stepName = "helpers.CheckFeature"
5624: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5625: stepName = "helpers.EdgeAt"
5626: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5627: stepName = "helpers.FlangeDiagnostic"
5628: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5629: stepName = "helpers.BodyVolume"
5630: volume15 = BodyVolume(doc)
5631: stepName = "model.MultiEdgeFlanges.Add"
5632: array81 = TypedArray("Object", New Object() {edge12})
5633: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array81, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5634: stepName = "helpers.CheckFeature"
5635: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02b"
5637: stepName = "helpers.BasePlane"
5638: plane1 = BasePlane(doc, "XY")
5639: stepName = "doc.ProfileSets.Add"
5640: ps2 = doc.ProfileSets.Add()
5641: stepName = "ps2.Profiles.Add"
5642: profile3 = ps2.Profiles.Add(plane1)
5643: stepName = "profile3.Lines2d.AddBy2Points"
5644: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5645: stepName = "profile3.Lines2d.AddBy2Points"
5646: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5647: stepName = "profile3.Lines2d.AddBy2Points"
5648: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5649: stepName = "profile3.Lines2d.AddBy2Points"
5650: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5651: stepName = "profile3.Relations2d.AddKeypoint"
5652: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5653: stepName = "profile3.Relations2d.AddKeypoint"
5654: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5655: stepName = "profile3.Relations2d.AddKeypoint"
5656: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5657: stepName = "profile3.Relations2d.AddKeypoint"
5658: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5659: stepName = "profile3.Relations2d.AddFix"
5660: profile3.Relations2d.AddFix(line4)
5661: stepName = "profile3.Relations2d.AddFix"
5662: profile3.Relations2d.AddFix(line6)
5663: stepName = "profile3.Dimensions.Constraint"
5664: profile3.Dimensions.Constraint = False
5665: stepName = "profile3.Dimensions.AddLength"
5666: dimension8 = profile3.Dimensions.AddLength(line4)
5667: stepName = "profile3.Dimensions.AddLength"
5668: dimension9 = profile3.Dimensions.AddLength(line5)
5669: stepName = "profile3.End"
5670: validation10 = profile3.[End](12)
5671: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5672: stepName = "profile3.Visible"
5673: profile3.Visible = False
5674: stepName = "doc.SetGlobalParameter"
5675: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5676: stepName = "doc.SetGlobalParameter"
5677: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5678: stepName = "doc.SetGlobalParameter"
5679: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5680: stepName = "helpers.BodyVolume"
5681: volume11 = BodyVolume(doc)
5682: stepName = "doc.Models.AddBaseTab"
5683: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5684: stepName = "helpers.CheckFeature"
5685: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5686: stepName = "helpers.EdgeAt"
5687: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5688: stepName = "helpers.FlangeDiagnostic"
5689: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.025, 0.001, 0.44, 1.5707963267948966)
5690: stepName = "helpers.BodyVolume"
5691: volume15 = BodyVolume(doc)
5692: stepName = "model.MultiEdgeFlanges.Add"
5693: array82 = TypedArray("Object", New Object() {edge12})
5694: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array82, 2, 0.025, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5695: stepName = "helpers.CheckFeature"
5696: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02c"
5698: stepName = "helpers.BasePlane"
5699: plane1 = BasePlane(doc, "XY")
5700: stepName = "doc.ProfileSets.Add"
5701: ps2 = doc.ProfileSets.Add()
5702: stepName = "ps2.Profiles.Add"
5703: profile3 = ps2.Profiles.Add(plane1)
5704: stepName = "profile3.Lines2d.AddBy2Points"
5705: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5706: stepName = "profile3.Lines2d.AddBy2Points"
5707: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5708: stepName = "profile3.Lines2d.AddBy2Points"
5709: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5710: stepName = "profile3.Lines2d.AddBy2Points"
5711: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5712: stepName = "profile3.Relations2d.AddKeypoint"
5713: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5714: stepName = "profile3.Relations2d.AddKeypoint"
5715: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5716: stepName = "profile3.Relations2d.AddKeypoint"
5717: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5718: stepName = "profile3.Relations2d.AddKeypoint"
5719: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5720: stepName = "profile3.Relations2d.AddFix"
5721: profile3.Relations2d.AddFix(line4)
5722: stepName = "profile3.Relations2d.AddFix"
5723: profile3.Relations2d.AddFix(line6)
5724: stepName = "profile3.Dimensions.Constraint"
5725: profile3.Dimensions.Constraint = False
5726: stepName = "profile3.Dimensions.AddLength"
5727: dimension8 = profile3.Dimensions.AddLength(line4)
5728: stepName = "profile3.Dimensions.AddLength"
5729: dimension9 = profile3.Dimensions.AddLength(line5)
5730: stepName = "profile3.End"
5731: validation10 = profile3.[End](12)
5732: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5733: stepName = "profile3.Visible"
5734: profile3.Visible = False
5735: stepName = "doc.SetGlobalParameter"
5736: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5737: stepName = "doc.SetGlobalParameter"
5738: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5739: stepName = "doc.SetGlobalParameter"
5740: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5741: stepName = "helpers.BodyVolume"
5742: volume11 = BodyVolume(doc)
5743: stepName = "doc.Models.AddBaseTab"
5744: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5745: stepName = "helpers.CheckFeature"
5746: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5747: stepName = "helpers.EdgeAt"
5748: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5749: stepName = "helpers.FlangeDiagnostic"
5750: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.0471975511965976)
5751: stepName = "helpers.BodyVolume"
5752: volume15 = BodyVolume(doc)
5753: stepName = "model.MultiEdgeFlanges.Add"
5754: array83 = TypedArray("Object", New Object() {edge12})
5755: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array83, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.0471975511965976, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5756: stepName = "helpers.CheckFeature"
5757: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02d"
5759: stepName = "helpers.BasePlane"
5760: plane1 = BasePlane(doc, "XY")
5761: stepName = "doc.ProfileSets.Add"
5762: ps2 = doc.ProfileSets.Add()
5763: stepName = "ps2.Profiles.Add"
5764: profile3 = ps2.Profiles.Add(plane1)
5765: stepName = "profile3.Lines2d.AddBy2Points"
5766: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5767: stepName = "profile3.Lines2d.AddBy2Points"
5768: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5769: stepName = "profile3.Lines2d.AddBy2Points"
5770: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5771: stepName = "profile3.Lines2d.AddBy2Points"
5772: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5773: stepName = "profile3.Relations2d.AddKeypoint"
5774: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5775: stepName = "profile3.Relations2d.AddKeypoint"
5776: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5777: stepName = "profile3.Relations2d.AddKeypoint"
5778: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5779: stepName = "profile3.Relations2d.AddKeypoint"
5780: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5781: stepName = "profile3.Relations2d.AddFix"
5782: profile3.Relations2d.AddFix(line4)
5783: stepName = "profile3.Relations2d.AddFix"
5784: profile3.Relations2d.AddFix(line6)
5785: stepName = "profile3.Dimensions.Constraint"
5786: profile3.Dimensions.Constraint = False
5787: stepName = "profile3.Dimensions.AddLength"
5788: dimension8 = profile3.Dimensions.AddLength(line4)
5789: stepName = "profile3.Dimensions.AddLength"
5790: dimension9 = profile3.Dimensions.AddLength(line5)
5791: stepName = "profile3.End"
5792: validation10 = profile3.[End](12)
5793: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5794: stepName = "profile3.Visible"
5795: profile3.Visible = False
5796: stepName = "doc.SetGlobalParameter"
5797: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5798: stepName = "doc.SetGlobalParameter"
5799: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5800: stepName = "doc.SetGlobalParameter"
5801: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5802: stepName = "helpers.BodyVolume"
5803: volume11 = BodyVolume(doc)
5804: stepName = "doc.Models.AddBaseTab"
5805: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5806: stepName = "helpers.CheckFeature"
5807: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5808: stepName = "helpers.EdgeAt"
5809: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5810: stepName = "helpers.FlangeDiagnostic"
5811: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5812: stepName = "helpers.BodyVolume"
5813: volume15 = BodyVolume(doc)
5814: stepName = "model.MultiEdgeFlanges.Add"
5815: array84 = TypedArray("Object", New Object() {edge12})
5816: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array84, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igInsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5817: stepName = "helpers.CheckFeature"
5818: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02e"
5820: stepName = "helpers.BasePlane"
5821: plane1 = BasePlane(doc, "XY")
5822: stepName = "doc.ProfileSets.Add"
5823: ps2 = doc.ProfileSets.Add()
5824: stepName = "ps2.Profiles.Add"
5825: profile3 = ps2.Profiles.Add(plane1)
5826: stepName = "profile3.Lines2d.AddBy2Points"
5827: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5828: stepName = "profile3.Lines2d.AddBy2Points"
5829: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5830: stepName = "profile3.Lines2d.AddBy2Points"
5831: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5832: stepName = "profile3.Lines2d.AddBy2Points"
5833: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5834: stepName = "profile3.Relations2d.AddKeypoint"
5835: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5836: stepName = "profile3.Relations2d.AddKeypoint"
5837: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5838: stepName = "profile3.Relations2d.AddKeypoint"
5839: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5840: stepName = "profile3.Relations2d.AddKeypoint"
5841: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5842: stepName = "profile3.Relations2d.AddFix"
5843: profile3.Relations2d.AddFix(line4)
5844: stepName = "profile3.Relations2d.AddFix"
5845: profile3.Relations2d.AddFix(line6)
5846: stepName = "profile3.Dimensions.Constraint"
5847: profile3.Dimensions.Constraint = False
5848: stepName = "profile3.Dimensions.AddLength"
5849: dimension8 = profile3.Dimensions.AddLength(line4)
5850: stepName = "profile3.Dimensions.AddLength"
5851: dimension9 = profile3.Dimensions.AddLength(line5)
5852: stepName = "profile3.End"
5853: validation10 = profile3.[End](12)
5854: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5855: stepName = "profile3.Visible"
5856: profile3.Visible = False
5857: stepName = "doc.SetGlobalParameter"
5858: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5859: stepName = "doc.SetGlobalParameter"
5860: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5861: stepName = "doc.SetGlobalParameter"
5862: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5863: stepName = "helpers.BodyVolume"
5864: volume11 = BodyVolume(doc)
5865: stepName = "doc.Models.AddBaseTab"
5866: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5867: stepName = "helpers.CheckFeature"
5868: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5869: stepName = "helpers.EdgeAt"
5870: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5871: stepName = "helpers.FlangeDiagnostic"
5872: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5873: stepName = "helpers.BodyVolume"
5874: volume15 = BodyVolume(doc)
5875: stepName = "model.MultiEdgeFlanges.Add"
5876: array85 = TypedArray("Object", New Object() {edge12})
5877: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array85, 2, 0.02, ApiConstant("FeaturePropertyConstants", "igOutside"), System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5878: stepName = "helpers.CheckFeature"
5879: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02f"
5881: stepName = "helpers.BasePlane"
5882: plane1 = BasePlane(doc, "XY")
5883: stepName = "doc.ProfileSets.Add"
5884: ps2 = doc.ProfileSets.Add()
5885: stepName = "ps2.Profiles.Add"
5886: profile3 = ps2.Profiles.Add(plane1)
5887: stepName = "profile3.Lines2d.AddBy2Points"
5888: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5889: stepName = "profile3.Lines2d.AddBy2Points"
5890: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5891: stepName = "profile3.Lines2d.AddBy2Points"
5892: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5893: stepName = "profile3.Lines2d.AddBy2Points"
5894: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5895: stepName = "profile3.Relations2d.AddKeypoint"
5896: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5897: stepName = "profile3.Relations2d.AddKeypoint"
5898: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5899: stepName = "profile3.Relations2d.AddKeypoint"
5900: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5901: stepName = "profile3.Relations2d.AddKeypoint"
5902: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5903: stepName = "profile3.Relations2d.AddFix"
5904: profile3.Relations2d.AddFix(line4)
5905: stepName = "profile3.Relations2d.AddFix"
5906: profile3.Relations2d.AddFix(line6)
5907: stepName = "profile3.Dimensions.Constraint"
5908: profile3.Dimensions.Constraint = False
5909: stepName = "profile3.Dimensions.AddLength"
5910: dimension8 = profile3.Dimensions.AddLength(line4)
5911: stepName = "profile3.Dimensions.AddLength"
5912: dimension9 = profile3.Dimensions.AddLength(line5)
5913: stepName = "profile3.End"
5914: validation10 = profile3.[End](12)
5915: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5916: stepName = "profile3.Visible"
5917: profile3.Visible = False
5918: stepName = "doc.SetGlobalParameter"
5919: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5920: stepName = "doc.SetGlobalParameter"
5921: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5922: stepName = "doc.SetGlobalParameter"
5923: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5924: stepName = "helpers.BodyVolume"
5925: volume11 = BodyVolume(doc)
5926: stepName = "doc.Models.AddBaseTab"
5927: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5928: stepName = "helpers.CheckFeature"
5929: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5930: stepName = "helpers.EdgeAt"
5931: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5932: stepName = "helpers.FlangeExtent"
5933: extent13 = FlangeExtent(edge12, "width")
5934: stepName = "helpers.FlangeWidth1"
5935: width114 = FlangeWidth1(edge12, "width", 0.02, 0.05)
5936: stepName = "helpers.FlangeWidth2"
5937: width215 = FlangeWidth2(edge12, "width", 0.02, 0.05)
5938: stepName = "helpers.FlangeDiagnostic"
5939: diagnostic16 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5940: stepName = "helpers.BodyVolume"
5941: volume18 = BodyVolume(doc)
5942: stepName = "model.MultiEdgeFlanges.Add"
5943: array86 = TypedArray("Object", New Object() {edge12})
5944: flange17 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array86, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, extent13, width114, width215, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5945: stepName = "helpers.CheckFeature"
5946: CheckFeature(doc, flange17, volume18, "add", "model.MultiEdgeFlanges.Add", False)
5947: stepName = "helpers.PartialFlange"
5948: PartialFlange(doc, model, 0.02, 0.05, -1.0)
            Case "S02g"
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
6002: extent13 = FlangeExtent(edge12, "offset")
6003: stepName = "helpers.FlangeWidth1"
6004: width114 = FlangeWidth1(edge12, "offset", 0.01, 0.03)
6005: stepName = "helpers.FlangeWidth2"
6006: width215 = FlangeWidth2(edge12, "offset", 0.01, 0.03)
6007: stepName = "helpers.FlangeDiagnostic"
6008: diagnostic16 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6009: stepName = "helpers.BodyVolume"
6010: volume18 = BodyVolume(doc)
6011: stepName = "model.MultiEdgeFlanges.Add"
6012: array87 = TypedArray("Object", New Object() {edge12})
6013: flange17 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array87, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, extent13, width114, width215, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6014: stepName = "helpers.CheckFeature"
6015: CheckFeature(doc, flange17, volume18, "add", "model.MultiEdgeFlanges.Add", False)
6016: stepName = "helpers.PartialFlange"
6017: PartialFlange(doc, model, 0.01, -1.0, 0.03)
            Case "S02h"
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
6070: stepName = "helpers.FlangeDiagnostic"
6071: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6072: stepName = "helpers.BodyVolume"
6073: volume15 = BodyVolume(doc)
6074: stepName = "model.MultiEdgeFlanges.Add"
6075: array88 = TypedArray("Object", New Object() {edge12})
6076: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array88, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6077: stepName = "helpers.CheckFeature"
6078: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6079: stepName = "helpers.FlangeRelief"
6080: FlangeRelief(flange14, "default", -1.0, 0.001)
            Case "S03a"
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
6131: stepName = "helpers.BodyVolume"
6132: volume12 = BodyVolume(doc)
6133: stepName = "helpers.MultiFlange"
6134: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6135: stepName = "helpers.CheckFeature"
6136: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03b"
6138: stepName = "helpers.BasePlane"
6139: plane1 = BasePlane(doc, "XY")
6140: stepName = "doc.ProfileSets.Add"
6141: ps2 = doc.ProfileSets.Add()
6142: stepName = "ps2.Profiles.Add"
6143: profile3 = ps2.Profiles.Add(plane1)
6144: stepName = "profile3.Lines2d.AddBy2Points"
6145: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6146: stepName = "profile3.Lines2d.AddBy2Points"
6147: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6148: stepName = "profile3.Lines2d.AddBy2Points"
6149: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6150: stepName = "profile3.Lines2d.AddBy2Points"
6151: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6152: stepName = "profile3.Relations2d.AddKeypoint"
6153: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6154: stepName = "profile3.Relations2d.AddKeypoint"
6155: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6156: stepName = "profile3.Relations2d.AddKeypoint"
6157: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6158: stepName = "profile3.Relations2d.AddKeypoint"
6159: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6160: stepName = "profile3.Relations2d.AddFix"
6161: profile3.Relations2d.AddFix(line4)
6162: stepName = "profile3.Relations2d.AddFix"
6163: profile3.Relations2d.AddFix(line6)
6164: stepName = "profile3.Dimensions.Constraint"
6165: profile3.Dimensions.Constraint = False
6166: stepName = "profile3.Dimensions.AddLength"
6167: dimension8 = profile3.Dimensions.AddLength(line4)
6168: stepName = "profile3.Dimensions.AddLength"
6169: dimension9 = profile3.Dimensions.AddLength(line5)
6170: stepName = "profile3.End"
6171: validation10 = profile3.[End](12)
6172: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6173: stepName = "profile3.Visible"
6174: profile3.Visible = False
6175: stepName = "doc.SetGlobalParameter"
6176: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6177: stepName = "doc.SetGlobalParameter"
6178: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6179: stepName = "doc.SetGlobalParameter"
6180: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6181: stepName = "helpers.BodyVolume"
6182: volume11 = BodyVolume(doc)
6183: stepName = "doc.Models.AddBaseTab"
6184: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6185: stepName = "helpers.CheckFeature"
6186: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6187: stepName = "helpers.BodyVolume"
6188: volume12 = BodyVolume(doc)
6189: stepName = "helpers.MultiFlange"
6190: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""square"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6191: stepName = "helpers.CheckFeature"
6192: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03c"
6194: stepName = "helpers.BasePlane"
6195: plane1 = BasePlane(doc, "XY")
6196: stepName = "doc.ProfileSets.Add"
6197: ps2 = doc.ProfileSets.Add()
6198: stepName = "ps2.Profiles.Add"
6199: profile3 = ps2.Profiles.Add(plane1)
6200: stepName = "profile3.Lines2d.AddBy2Points"
6201: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6202: stepName = "profile3.Lines2d.AddBy2Points"
6203: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6204: stepName = "profile3.Lines2d.AddBy2Points"
6205: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6206: stepName = "profile3.Lines2d.AddBy2Points"
6207: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6208: stepName = "profile3.Relations2d.AddKeypoint"
6209: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6210: stepName = "profile3.Relations2d.AddKeypoint"
6211: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6212: stepName = "profile3.Relations2d.AddKeypoint"
6213: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6214: stepName = "profile3.Relations2d.AddKeypoint"
6215: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6216: stepName = "profile3.Relations2d.AddFix"
6217: profile3.Relations2d.AddFix(line4)
6218: stepName = "profile3.Relations2d.AddFix"
6219: profile3.Relations2d.AddFix(line6)
6220: stepName = "profile3.Dimensions.Constraint"
6221: profile3.Dimensions.Constraint = False
6222: stepName = "profile3.Dimensions.AddLength"
6223: dimension8 = profile3.Dimensions.AddLength(line4)
6224: stepName = "profile3.Dimensions.AddLength"
6225: dimension9 = profile3.Dimensions.AddLength(line5)
6226: stepName = "profile3.End"
6227: validation10 = profile3.[End](12)
6228: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6229: stepName = "profile3.Visible"
6230: profile3.Visible = False
6231: stepName = "doc.SetGlobalParameter"
6232: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6233: stepName = "doc.SetGlobalParameter"
6234: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6235: stepName = "doc.SetGlobalParameter"
6236: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6237: stepName = "helpers.BodyVolume"
6238: volume11 = BodyVolume(doc)
6239: stepName = "doc.Models.AddBaseTab"
6240: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6241: stepName = "helpers.CheckFeature"
6242: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6243: stepName = "helpers.BodyVolume"
6244: volume12 = BodyVolume(doc)
6245: stepName = "helpers.MultiFlange"
6246: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""tear"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6247: stepName = "helpers.CheckFeature"
6248: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03d"
6250: stepName = "helpers.BasePlane"
6251: plane1 = BasePlane(doc, "XY")
6252: stepName = "doc.ProfileSets.Add"
6253: ps2 = doc.ProfileSets.Add()
6254: stepName = "ps2.Profiles.Add"
6255: profile3 = ps2.Profiles.Add(plane1)
6256: stepName = "profile3.Lines2d.AddBy2Points"
6257: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6258: stepName = "profile3.Lines2d.AddBy2Points"
6259: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6260: stepName = "profile3.Lines2d.AddBy2Points"
6261: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6262: stepName = "profile3.Lines2d.AddBy2Points"
6263: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6264: stepName = "profile3.Relations2d.AddKeypoint"
6265: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6266: stepName = "profile3.Relations2d.AddKeypoint"
6267: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6268: stepName = "profile3.Relations2d.AddKeypoint"
6269: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6270: stepName = "profile3.Relations2d.AddKeypoint"
6271: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6272: stepName = "profile3.Relations2d.AddFix"
6273: profile3.Relations2d.AddFix(line4)
6274: stepName = "profile3.Relations2d.AddFix"
6275: profile3.Relations2d.AddFix(line6)
6276: stepName = "profile3.Dimensions.Constraint"
6277: profile3.Dimensions.Constraint = False
6278: stepName = "profile3.Dimensions.AddLength"
6279: dimension8 = profile3.Dimensions.AddLength(line4)
6280: stepName = "profile3.Dimensions.AddLength"
6281: dimension9 = profile3.Dimensions.AddLength(line5)
6282: stepName = "profile3.End"
6283: validation10 = profile3.[End](12)
6284: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6285: stepName = "profile3.Visible"
6286: profile3.Visible = False
6287: stepName = "doc.SetGlobalParameter"
6288: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6289: stepName = "doc.SetGlobalParameter"
6290: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6291: stepName = "doc.SetGlobalParameter"
6292: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6293: stepName = "helpers.BodyVolume"
6294: volume11 = BodyVolume(doc)
6295: stepName = "doc.Models.AddBaseTab"
6296: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6297: stepName = "helpers.CheckFeature"
6298: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6299: stepName = "helpers.BodyVolume"
6300: volume12 = BodyVolume(doc)
6301: stepName = "helpers.MultiFlange"
6302: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":5,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6303: stepName = "helpers.CheckFeature"
6304: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03e"
6306: stepName = "helpers.BasePlane"
6307: plane1 = BasePlane(doc, "XY")
6308: stepName = "doc.ProfileSets.Add"
6309: ps2 = doc.ProfileSets.Add()
6310: stepName = "ps2.Profiles.Add"
6311: profile3 = ps2.Profiles.Add(plane1)
6312: stepName = "profile3.Lines2d.AddBy2Points"
6313: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6314: stepName = "profile3.Lines2d.AddBy2Points"
6315: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6316: stepName = "profile3.Lines2d.AddBy2Points"
6317: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6318: stepName = "profile3.Lines2d.AddBy2Points"
6319: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6320: stepName = "profile3.Relations2d.AddKeypoint"
6321: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6322: stepName = "profile3.Relations2d.AddKeypoint"
6323: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6324: stepName = "profile3.Relations2d.AddKeypoint"
6325: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6326: stepName = "profile3.Relations2d.AddKeypoint"
6327: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6328: stepName = "profile3.Relations2d.AddFix"
6329: profile3.Relations2d.AddFix(line4)
6330: stepName = "profile3.Relations2d.AddFix"
6331: profile3.Relations2d.AddFix(line6)
6332: stepName = "profile3.Dimensions.Constraint"
6333: profile3.Dimensions.Constraint = False
6334: stepName = "profile3.Dimensions.AddLength"
6335: dimension8 = profile3.Dimensions.AddLength(line4)
6336: stepName = "profile3.Dimensions.AddLength"
6337: dimension9 = profile3.Dimensions.AddLength(line5)
6338: stepName = "profile3.End"
6339: validation10 = profile3.[End](12)
6340: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6341: stepName = "profile3.Visible"
6342: profile3.Visible = False
6343: stepName = "doc.SetGlobalParameter"
6344: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6345: stepName = "doc.SetGlobalParameter"
6346: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6347: stepName = "doc.SetGlobalParameter"
6348: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6349: stepName = "helpers.BodyVolume"
6350: volume11 = BodyVolume(doc)
6351: stepName = "doc.Models.AddBaseTab"
6352: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6353: stepName = "helpers.CheckFeature"
6354: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6355: stepName = "helpers.BodyVolume"
6356: volume12 = BodyVolume(doc)
6357: stepName = "helpers.MultiFlange"
6358: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.8}", 0.002, 0.001, 0.44)
6359: stepName = "helpers.CheckFeature"
6360: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S04a"
6362: stepName = "helpers.BasePlane"
6363: plane1 = BasePlane(doc, "XY")
6364: stepName = "doc.ProfileSets.Add"
6365: ps2 = doc.ProfileSets.Add()
6366: stepName = "ps2.Profiles.Add"
6367: profile3 = ps2.Profiles.Add(plane1)
6368: stepName = "profile3.Lines2d.AddBy2Points"
6369: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6370: stepName = "profile3.Lines2d.AddBy2Points"
6371: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6372: stepName = "profile3.Lines2d.AddBy2Points"
6373: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6374: stepName = "profile3.Lines2d.AddBy2Points"
6375: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6376: stepName = "profile3.Relations2d.AddKeypoint"
6377: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6378: stepName = "profile3.Relations2d.AddKeypoint"
6379: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6380: stepName = "profile3.Relations2d.AddKeypoint"
6381: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6382: stepName = "profile3.Relations2d.AddKeypoint"
6383: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6384: stepName = "profile3.Relations2d.AddFix"
6385: profile3.Relations2d.AddFix(line4)
6386: stepName = "profile3.Relations2d.AddFix"
6387: profile3.Relations2d.AddFix(line6)
6388: stepName = "profile3.Dimensions.Constraint"
6389: profile3.Dimensions.Constraint = False
6390: stepName = "profile3.Dimensions.AddLength"
6391: dimension8 = profile3.Dimensions.AddLength(line4)
6392: stepName = "profile3.Dimensions.AddLength"
6393: dimension9 = profile3.Dimensions.AddLength(line5)
6394: stepName = "profile3.End"
6395: validation10 = profile3.[End](12)
6396: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6397: stepName = "profile3.Visible"
6398: profile3.Visible = False
6399: stepName = "doc.SetGlobalParameter"
6400: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6401: stepName = "doc.SetGlobalParameter"
6402: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6403: stepName = "doc.SetGlobalParameter"
6404: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6405: stepName = "helpers.BodyVolume"
6406: volume11 = BodyVolume(doc)
6407: stepName = "doc.Models.AddBaseTab"
6408: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6409: stepName = "helpers.CheckFeature"
6410: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6411: stepName = "helpers.EdgeAt"
6412: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6413: stepName = "helpers.FlangeDiagnostic"
6414: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6415: stepName = "helpers.BodyVolume"
6416: volume15 = BodyVolume(doc)
6417: stepName = "model.MultiEdgeFlanges.Add"
6418: array89 = TypedArray("Object", New Object() {edge12})
6419: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array89, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6420: stepName = "helpers.CheckFeature"
6421: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6422: stepName = "helpers.BodyVolume"
6423: volume16 = BodyVolume(doc)
6424: stepName = "helpers.MakeHem"
6425: hem17 = MakeHem(doc, model, "single", "-Y", 0.001, 0.008, 0.002, 0.44)
6426: stepName = "helpers.CheckFeature"
6427: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04b"
6429: stepName = "helpers.BasePlane"
6430: plane1 = BasePlane(doc, "XY")
6431: stepName = "doc.ProfileSets.Add"
6432: ps2 = doc.ProfileSets.Add()
6433: stepName = "ps2.Profiles.Add"
6434: profile3 = ps2.Profiles.Add(plane1)
6435: stepName = "profile3.Lines2d.AddBy2Points"
6436: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6437: stepName = "profile3.Lines2d.AddBy2Points"
6438: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6439: stepName = "profile3.Lines2d.AddBy2Points"
6440: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6441: stepName = "profile3.Lines2d.AddBy2Points"
6442: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6443: stepName = "profile3.Relations2d.AddKeypoint"
6444: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6445: stepName = "profile3.Relations2d.AddKeypoint"
6446: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6447: stepName = "profile3.Relations2d.AddKeypoint"
6448: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6449: stepName = "profile3.Relations2d.AddKeypoint"
6450: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6451: stepName = "profile3.Relations2d.AddFix"
6452: profile3.Relations2d.AddFix(line4)
6453: stepName = "profile3.Relations2d.AddFix"
6454: profile3.Relations2d.AddFix(line6)
6455: stepName = "profile3.Dimensions.Constraint"
6456: profile3.Dimensions.Constraint = False
6457: stepName = "profile3.Dimensions.AddLength"
6458: dimension8 = profile3.Dimensions.AddLength(line4)
6459: stepName = "profile3.Dimensions.AddLength"
6460: dimension9 = profile3.Dimensions.AddLength(line5)
6461: stepName = "profile3.End"
6462: validation10 = profile3.[End](12)
6463: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6464: stepName = "profile3.Visible"
6465: profile3.Visible = False
6466: stepName = "doc.SetGlobalParameter"
6467: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6468: stepName = "doc.SetGlobalParameter"
6469: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6470: stepName = "doc.SetGlobalParameter"
6471: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6472: stepName = "helpers.BodyVolume"
6473: volume11 = BodyVolume(doc)
6474: stepName = "doc.Models.AddBaseTab"
6475: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6476: stepName = "helpers.CheckFeature"
6477: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6478: stepName = "helpers.EdgeAt"
6479: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6480: stepName = "helpers.FlangeDiagnostic"
6481: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6482: stepName = "helpers.BodyVolume"
6483: volume15 = BodyVolume(doc)
6484: stepName = "model.MultiEdgeFlanges.Add"
6485: array90 = TypedArray("Object", New Object() {edge12})
6486: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array90, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6487: stepName = "helpers.CheckFeature"
6488: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6489: stepName = "helpers.BodyVolume"
6490: volume16 = BodyVolume(doc)
6491: stepName = "helpers.MakeHem"
6492: hem17 = MakeHem(doc, model, "single", "-Y", 0.0015, 0.008, 0.002, 0.44)
6493: stepName = "helpers.CheckFeature"
6494: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04c"
6496: stepName = "helpers.BasePlane"
6497: plane1 = BasePlane(doc, "XY")
6498: stepName = "doc.ProfileSets.Add"
6499: ps2 = doc.ProfileSets.Add()
6500: stepName = "ps2.Profiles.Add"
6501: profile3 = ps2.Profiles.Add(plane1)
6502: stepName = "profile3.Lines2d.AddBy2Points"
6503: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6504: stepName = "profile3.Lines2d.AddBy2Points"
6505: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6506: stepName = "profile3.Lines2d.AddBy2Points"
6507: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6508: stepName = "profile3.Lines2d.AddBy2Points"
6509: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6510: stepName = "profile3.Relations2d.AddKeypoint"
6511: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6512: stepName = "profile3.Relations2d.AddKeypoint"
6513: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6514: stepName = "profile3.Relations2d.AddKeypoint"
6515: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6516: stepName = "profile3.Relations2d.AddKeypoint"
6517: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6518: stepName = "profile3.Relations2d.AddFix"
6519: profile3.Relations2d.AddFix(line4)
6520: stepName = "profile3.Relations2d.AddFix"
6521: profile3.Relations2d.AddFix(line6)
6522: stepName = "profile3.Dimensions.Constraint"
6523: profile3.Dimensions.Constraint = False
6524: stepName = "profile3.Dimensions.AddLength"
6525: dimension8 = profile3.Dimensions.AddLength(line4)
6526: stepName = "profile3.Dimensions.AddLength"
6527: dimension9 = profile3.Dimensions.AddLength(line5)
6528: stepName = "profile3.End"
6529: validation10 = profile3.[End](12)
6530: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6531: stepName = "profile3.Visible"
6532: profile3.Visible = False
6533: stepName = "doc.SetGlobalParameter"
6534: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6535: stepName = "doc.SetGlobalParameter"
6536: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6537: stepName = "doc.SetGlobalParameter"
6538: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6539: stepName = "helpers.BodyVolume"
6540: volume11 = BodyVolume(doc)
6541: stepName = "doc.Models.AddBaseTab"
6542: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6543: stepName = "helpers.CheckFeature"
6544: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6545: stepName = "helpers.EdgeAt"
6546: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6547: stepName = "helpers.FlangeDiagnostic"
6548: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6549: stepName = "helpers.BodyVolume"
6550: volume15 = BodyVolume(doc)
6551: stepName = "model.MultiEdgeFlanges.Add"
6552: array91 = TypedArray("Object", New Object() {edge12})
6553: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array91, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6554: stepName = "helpers.CheckFeature"
6555: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6556: stepName = "helpers.BodyVolume"
6557: volume16 = BodyVolume(doc)
6558: stepName = "helpers.MakeHem"
6559: hem17 = MakeHem(doc, model, "double", "-Y", -1.0, -1.0, 0.002, 0.44)
6560: stepName = "helpers.CheckFeature"
6561: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04d"
6563: stepName = "helpers.BasePlane"
6564: plane1 = BasePlane(doc, "XY")
6565: stepName = "doc.ProfileSets.Add"
6566: ps2 = doc.ProfileSets.Add()
6567: stepName = "ps2.Profiles.Add"
6568: profile3 = ps2.Profiles.Add(plane1)
6569: stepName = "profile3.Lines2d.AddBy2Points"
6570: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6571: stepName = "profile3.Lines2d.AddBy2Points"
6572: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6573: stepName = "profile3.Lines2d.AddBy2Points"
6574: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6575: stepName = "profile3.Lines2d.AddBy2Points"
6576: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6577: stepName = "profile3.Relations2d.AddKeypoint"
6578: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6579: stepName = "profile3.Relations2d.AddKeypoint"
6580: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6581: stepName = "profile3.Relations2d.AddKeypoint"
6582: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6583: stepName = "profile3.Relations2d.AddKeypoint"
6584: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6585: stepName = "profile3.Relations2d.AddFix"
6586: profile3.Relations2d.AddFix(line4)
6587: stepName = "profile3.Relations2d.AddFix"
6588: profile3.Relations2d.AddFix(line6)
6589: stepName = "profile3.Dimensions.Constraint"
6590: profile3.Dimensions.Constraint = False
6591: stepName = "profile3.Dimensions.AddLength"
6592: dimension8 = profile3.Dimensions.AddLength(line4)
6593: stepName = "profile3.Dimensions.AddLength"
6594: dimension9 = profile3.Dimensions.AddLength(line5)
6595: stepName = "profile3.End"
6596: validation10 = profile3.[End](12)
6597: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6598: stepName = "profile3.Visible"
6599: profile3.Visible = False
6600: stepName = "doc.SetGlobalParameter"
6601: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6602: stepName = "doc.SetGlobalParameter"
6603: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6604: stepName = "doc.SetGlobalParameter"
6605: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6606: stepName = "helpers.BodyVolume"
6607: volume11 = BodyVolume(doc)
6608: stepName = "doc.Models.AddBaseTab"
6609: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6610: stepName = "helpers.CheckFeature"
6611: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6612: stepName = "helpers.EdgeAt"
6613: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6614: stepName = "helpers.FlangeDiagnostic"
6615: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6616: stepName = "helpers.BodyVolume"
6617: volume15 = BodyVolume(doc)
6618: stepName = "model.MultiEdgeFlanges.Add"
6619: array92 = TypedArray("Object", New Object() {edge12})
6620: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array92, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6621: stepName = "helpers.CheckFeature"
6622: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6623: stepName = "helpers.BodyVolume"
6624: volume16 = BodyVolume(doc)
6625: stepName = "helpers.MakeHem"
6626: hem17 = MakeHem(doc, model, "teardrop", "-Y", -1.0, -1.0, 0.002, 0.44)
6627: stepName = "helpers.CheckFeature"
6628: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04e"
6630: stepName = "helpers.BasePlane"
6631: plane1 = BasePlane(doc, "XY")
6632: stepName = "doc.ProfileSets.Add"
6633: ps2 = doc.ProfileSets.Add()
6634: stepName = "ps2.Profiles.Add"
6635: profile3 = ps2.Profiles.Add(plane1)
6636: stepName = "profile3.Lines2d.AddBy2Points"
6637: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6638: stepName = "profile3.Lines2d.AddBy2Points"
6639: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6640: stepName = "profile3.Lines2d.AddBy2Points"
6641: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6642: stepName = "profile3.Lines2d.AddBy2Points"
6643: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6644: stepName = "profile3.Relations2d.AddKeypoint"
6645: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6646: stepName = "profile3.Relations2d.AddKeypoint"
6647: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6648: stepName = "profile3.Relations2d.AddKeypoint"
6649: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6650: stepName = "profile3.Relations2d.AddKeypoint"
6651: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6652: stepName = "profile3.Relations2d.AddFix"
6653: profile3.Relations2d.AddFix(line4)
6654: stepName = "profile3.Relations2d.AddFix"
6655: profile3.Relations2d.AddFix(line6)
6656: stepName = "profile3.Dimensions.Constraint"
6657: profile3.Dimensions.Constraint = False
6658: stepName = "profile3.Dimensions.AddLength"
6659: dimension8 = profile3.Dimensions.AddLength(line4)
6660: stepName = "profile3.Dimensions.AddLength"
6661: dimension9 = profile3.Dimensions.AddLength(line5)
6662: stepName = "profile3.End"
6663: validation10 = profile3.[End](12)
6664: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6665: stepName = "profile3.Visible"
6666: profile3.Visible = False
6667: stepName = "doc.SetGlobalParameter"
6668: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6669: stepName = "doc.SetGlobalParameter"
6670: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6671: stepName = "doc.SetGlobalParameter"
6672: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6673: stepName = "helpers.BodyVolume"
6674: volume11 = BodyVolume(doc)
6675: stepName = "doc.Models.AddBaseTab"
6676: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6677: stepName = "helpers.CheckFeature"
6678: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6679: stepName = "helpers.EdgeAt"
6680: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6681: stepName = "helpers.FlangeDiagnostic"
6682: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6683: stepName = "helpers.BodyVolume"
6684: volume15 = BodyVolume(doc)
6685: stepName = "model.MultiEdgeFlanges.Add"
6686: array93 = TypedArray("Object", New Object() {edge12})
6687: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array93, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6688: stepName = "helpers.CheckFeature"
6689: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6690: stepName = "helpers.BodyVolume"
6691: volume16 = BodyVolume(doc)
6692: stepName = "helpers.MakeHem"
6693: hem17 = MakeHem(doc, model, "rolled", "-Y", -1.0, -1.0, 0.002, 0.44)
6694: stepName = "helpers.CheckFeature"
6695: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04f"
6697: stepName = "helpers.BasePlane"
6698: plane1 = BasePlane(doc, "XY")
6699: stepName = "doc.ProfileSets.Add"
6700: ps2 = doc.ProfileSets.Add()
6701: stepName = "ps2.Profiles.Add"
6702: profile3 = ps2.Profiles.Add(plane1)
6703: stepName = "profile3.Lines2d.AddBy2Points"
6704: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6705: stepName = "profile3.Lines2d.AddBy2Points"
6706: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6707: stepName = "profile3.Lines2d.AddBy2Points"
6708: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6709: stepName = "profile3.Lines2d.AddBy2Points"
6710: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6711: stepName = "profile3.Relations2d.AddKeypoint"
6712: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6713: stepName = "profile3.Relations2d.AddKeypoint"
6714: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6715: stepName = "profile3.Relations2d.AddKeypoint"
6716: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6717: stepName = "profile3.Relations2d.AddKeypoint"
6718: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6719: stepName = "profile3.Relations2d.AddFix"
6720: profile3.Relations2d.AddFix(line4)
6721: stepName = "profile3.Relations2d.AddFix"
6722: profile3.Relations2d.AddFix(line6)
6723: stepName = "profile3.Dimensions.Constraint"
6724: profile3.Dimensions.Constraint = False
6725: stepName = "profile3.Dimensions.AddLength"
6726: dimension8 = profile3.Dimensions.AddLength(line4)
6727: stepName = "profile3.Dimensions.AddLength"
6728: dimension9 = profile3.Dimensions.AddLength(line5)
6729: stepName = "profile3.End"
6730: validation10 = profile3.[End](12)
6731: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6732: stepName = "profile3.Visible"
6733: profile3.Visible = False
6734: stepName = "doc.SetGlobalParameter"
6735: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6736: stepName = "doc.SetGlobalParameter"
6737: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6738: stepName = "doc.SetGlobalParameter"
6739: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6740: stepName = "helpers.BodyVolume"
6741: volume11 = BodyVolume(doc)
6742: stepName = "doc.Models.AddBaseTab"
6743: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6744: stepName = "helpers.CheckFeature"
6745: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6746: stepName = "helpers.EdgeAt"
6747: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6748: stepName = "helpers.FlangeDiagnostic"
6749: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6750: stepName = "helpers.BodyVolume"
6751: volume15 = BodyVolume(doc)
6752: stepName = "model.MultiEdgeFlanges.Add"
6753: array94 = TypedArray("Object", New Object() {edge12})
6754: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array94, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6755: stepName = "helpers.CheckFeature"
6756: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6757: stepName = "helpers.BodyVolume"
6758: volume16 = BodyVolume(doc)
6759: stepName = "helpers.MakeHem"
6760: hem17 = MakeHem(doc, model, "single", "+Y", 0.001, 0.008, 0.002, 0.44)
6761: stepName = "helpers.CheckFeature"
6762: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04g"
6764: stepName = "helpers.BasePlane"
6765: plane1 = BasePlane(doc, "XY")
6766: stepName = "doc.ProfileSets.Add"
6767: ps2 = doc.ProfileSets.Add()
6768: stepName = "ps2.Profiles.Add"
6769: profile3 = ps2.Profiles.Add(plane1)
6770: stepName = "profile3.Lines2d.AddBy2Points"
6771: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6772: stepName = "profile3.Lines2d.AddBy2Points"
6773: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6774: stepName = "profile3.Lines2d.AddBy2Points"
6775: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6776: stepName = "profile3.Lines2d.AddBy2Points"
6777: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6778: stepName = "profile3.Relations2d.AddKeypoint"
6779: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6780: stepName = "profile3.Relations2d.AddKeypoint"
6781: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6782: stepName = "profile3.Relations2d.AddKeypoint"
6783: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6784: stepName = "profile3.Relations2d.AddKeypoint"
6785: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6786: stepName = "profile3.Relations2d.AddFix"
6787: profile3.Relations2d.AddFix(line4)
6788: stepName = "profile3.Relations2d.AddFix"
6789: profile3.Relations2d.AddFix(line6)
6790: stepName = "profile3.Dimensions.Constraint"
6791: profile3.Dimensions.Constraint = False
6792: stepName = "profile3.Dimensions.AddLength"
6793: dimension8 = profile3.Dimensions.AddLength(line4)
6794: stepName = "profile3.Dimensions.AddLength"
6795: dimension9 = profile3.Dimensions.AddLength(line5)
6796: stepName = "profile3.End"
6797: validation10 = profile3.[End](12)
6798: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6799: stepName = "profile3.Visible"
6800: profile3.Visible = False
6801: stepName = "doc.SetGlobalParameter"
6802: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6803: stepName = "doc.SetGlobalParameter"
6804: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6805: stepName = "doc.SetGlobalParameter"
6806: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6807: stepName = "helpers.BodyVolume"
6808: volume11 = BodyVolume(doc)
6809: stepName = "doc.Models.AddBaseTab"
6810: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6811: stepName = "helpers.CheckFeature"
6812: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6813: stepName = "helpers.EdgeAt"
6814: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6815: stepName = "helpers.FlangeDiagnostic"
6816: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6817: stepName = "helpers.BodyVolume"
6818: volume15 = BodyVolume(doc)
6819: stepName = "model.MultiEdgeFlanges.Add"
6820: array95 = TypedArray("Object", New Object() {edge12})
6821: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array95, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6822: stepName = "helpers.CheckFeature"
6823: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6824: stepName = "helpers.BodyVolume"
6825: volume16 = BodyVolume(doc)
6826: stepName = "helpers.MakeHem"
6827: hem17 = MakeHem(doc, model, "single", "-Y", 0.001, 0.012, 0.002, 0.44)
6828: stepName = "helpers.CheckFeature"
6829: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S05a"
6831: stepName = "helpers.BasePlane"
6832: plane1 = BasePlane(doc, "XY")
6833: stepName = "doc.ProfileSets.Add"
6834: ps2 = doc.ProfileSets.Add()
6835: stepName = "ps2.Profiles.Add"
6836: profile3 = ps2.Profiles.Add(plane1)
6837: stepName = "profile3.Lines2d.AddBy2Points"
6838: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6839: stepName = "profile3.Lines2d.AddBy2Points"
6840: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6841: stepName = "profile3.Lines2d.AddBy2Points"
6842: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6843: stepName = "profile3.Lines2d.AddBy2Points"
6844: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6845: stepName = "profile3.Relations2d.AddKeypoint"
6846: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6847: stepName = "profile3.Relations2d.AddKeypoint"
6848: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6849: stepName = "profile3.Relations2d.AddKeypoint"
6850: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6851: stepName = "profile3.Relations2d.AddKeypoint"
6852: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6853: stepName = "profile3.Relations2d.AddFix"
6854: profile3.Relations2d.AddFix(line4)
6855: stepName = "profile3.Relations2d.AddFix"
6856: profile3.Relations2d.AddFix(line6)
6857: stepName = "profile3.Dimensions.Constraint"
6858: profile3.Dimensions.Constraint = False
6859: stepName = "profile3.Dimensions.AddLength"
6860: dimension8 = profile3.Dimensions.AddLength(line4)
6861: stepName = "profile3.Dimensions.AddLength"
6862: dimension9 = profile3.Dimensions.AddLength(line5)
6863: stepName = "profile3.End"
6864: validation10 = profile3.[End](12)
6865: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6866: stepName = "profile3.Visible"
6867: profile3.Visible = False
6868: stepName = "doc.SetGlobalParameter"
6869: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6870: stepName = "doc.SetGlobalParameter"
6871: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6872: stepName = "doc.SetGlobalParameter"
6873: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6874: stepName = "helpers.BodyVolume"
6875: volume11 = BodyVolume(doc)
6876: stepName = "doc.Models.AddBaseTab"
6877: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6878: stepName = "helpers.CheckFeature"
6879: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6880: stepName = "helpers.BodyVolume"
6881: volume12 = BodyVolume(doc)
6882: stepName = "helpers.MultiFlange"
6883: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6884: stepName = "helpers.CheckFeature"
6885: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
6886: stepName = "helpers.MakeFlatPattern"
6887: MakeFlatPattern(doc, model)
            Case "S06a"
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
6945: array96 = TypedArray("Object", New Object() {edge12})
6946: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array96, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), ApiConstant("FlangeFeatureConstants", "seFlangeBendReliefRound"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6947: stepName = "helpers.CheckFeature"
6948: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6949: stepName = "helpers.FlangeRelief"
6950: FlangeRelief(flange14, "round", 0.003, -1.0)
            Case "S06b"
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
7008: array97 = TypedArray("Object", New Object() {edge12})
7009: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array97, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7010: stepName = "helpers.CheckFeature"
7011: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
7012: stepName = "helpers.FlangeRelief"
7013: FlangeRelief(flange14, "straight", 0.003, -1.0)
            Case "S06c"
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
7071: array98 = TypedArray("Object", New Object() {edge12})
7072: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array98, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7073: stepName = "helpers.CheckFeature"
7074: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
7075: stepName = "helpers.FlangeRelief"
7076: FlangeRelief(flange14, "default", 0.003, -1.0)
            Case "S06d"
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
7134: array99 = TypedArray("Object", New Object() {edge12})
7135: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array99, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), ApiConstant("FlangeFeatureConstants", "seFlangeBendReliefRound"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7136: stepName = "helpers.CheckFeature"
7137: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
7138: stepName = "helpers.FlangeRelief"
7139: FlangeRelief(flange14, "round", -1.0, -1.0)
            Case "S07a"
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
7191: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
7192: stepName = "helpers.BodyVolume"
7193: volume14 = BodyVolume(doc)
7194: stepName = "model.Rounds.Add"
7195: array100 = TypedArray("Edge", New Object() {edge12})
7196: array101 = TypedArray("Double", New Object() {0.003})
7197: round13 = model.Rounds.Add(1, array100, array101)
7198: stepName = "helpers.CheckFeature"
7199: CheckFeature(doc, round13, volume14, "change", "model.Rounds.Add", False)
            Case "S07b"
7201: stepName = "helpers.BasePlane"
7202: plane1 = BasePlane(doc, "XY")
7203: stepName = "doc.ProfileSets.Add"
7204: ps2 = doc.ProfileSets.Add()
7205: stepName = "ps2.Profiles.Add"
7206: profile3 = ps2.Profiles.Add(plane1)
7207: stepName = "profile3.Lines2d.AddBy2Points"
7208: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7209: stepName = "profile3.Lines2d.AddBy2Points"
7210: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7211: stepName = "profile3.Lines2d.AddBy2Points"
7212: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7213: stepName = "profile3.Lines2d.AddBy2Points"
7214: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7215: stepName = "profile3.Relations2d.AddKeypoint"
7216: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7217: stepName = "profile3.Relations2d.AddKeypoint"
7218: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7219: stepName = "profile3.Relations2d.AddKeypoint"
7220: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7221: stepName = "profile3.Relations2d.AddKeypoint"
7222: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7223: stepName = "profile3.Relations2d.AddFix"
7224: profile3.Relations2d.AddFix(line4)
7225: stepName = "profile3.Relations2d.AddFix"
7226: profile3.Relations2d.AddFix(line6)
7227: stepName = "profile3.Dimensions.Constraint"
7228: profile3.Dimensions.Constraint = False
7229: stepName = "profile3.Dimensions.AddLength"
7230: dimension8 = profile3.Dimensions.AddLength(line4)
7231: stepName = "profile3.Dimensions.AddLength"
7232: dimension9 = profile3.Dimensions.AddLength(line5)
7233: stepName = "profile3.End"
7234: validation10 = profile3.[End](12)
7235: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7236: stepName = "profile3.Visible"
7237: profile3.Visible = False
7238: stepName = "doc.SetGlobalParameter"
7239: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7240: stepName = "doc.SetGlobalParameter"
7241: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7242: stepName = "doc.SetGlobalParameter"
7243: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7244: stepName = "helpers.BodyVolume"
7245: volume11 = BodyVolume(doc)
7246: stepName = "doc.Models.AddBaseTab"
7247: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7248: stepName = "helpers.CheckFeature"
7249: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7250: stepName = "helpers.EdgeAt"
7251: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
7252: stepName = "helpers.BodyVolume"
7253: volume14 = BodyVolume(doc)
7254: stepName = "model.Rounds.Add"
7255: array102 = TypedArray("Edge", New Object() {edge12})
7256: array103 = TypedArray("Double", New Object() {0.005})
7257: round13 = model.Rounds.Add(1, array102, array103)
7258: stepName = "helpers.CheckFeature"
7259: CheckFeature(doc, round13, volume14, "change", "model.Rounds.Add", False)
            Case "S07c"
7261: stepName = "helpers.BasePlane"
7262: plane1 = BasePlane(doc, "XY")
7263: stepName = "doc.ProfileSets.Add"
7264: ps2 = doc.ProfileSets.Add()
7265: stepName = "ps2.Profiles.Add"
7266: profile3 = ps2.Profiles.Add(plane1)
7267: stepName = "profile3.Lines2d.AddBy2Points"
7268: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7269: stepName = "profile3.Lines2d.AddBy2Points"
7270: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7271: stepName = "profile3.Lines2d.AddBy2Points"
7272: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7273: stepName = "profile3.Lines2d.AddBy2Points"
7274: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7275: stepName = "profile3.Relations2d.AddKeypoint"
7276: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7277: stepName = "profile3.Relations2d.AddKeypoint"
7278: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7279: stepName = "profile3.Relations2d.AddKeypoint"
7280: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7281: stepName = "profile3.Relations2d.AddKeypoint"
7282: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7283: stepName = "profile3.Relations2d.AddFix"
7284: profile3.Relations2d.AddFix(line4)
7285: stepName = "profile3.Relations2d.AddFix"
7286: profile3.Relations2d.AddFix(line6)
7287: stepName = "profile3.Dimensions.Constraint"
7288: profile3.Dimensions.Constraint = False
7289: stepName = "profile3.Dimensions.AddLength"
7290: dimension8 = profile3.Dimensions.AddLength(line4)
7291: stepName = "profile3.Dimensions.AddLength"
7292: dimension9 = profile3.Dimensions.AddLength(line5)
7293: stepName = "profile3.End"
7294: validation10 = profile3.[End](12)
7295: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7296: stepName = "profile3.Visible"
7297: profile3.Visible = False
7298: stepName = "doc.SetGlobalParameter"
7299: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7300: stepName = "doc.SetGlobalParameter"
7301: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7302: stepName = "doc.SetGlobalParameter"
7303: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7304: stepName = "helpers.BodyVolume"
7305: volume11 = BodyVolume(doc)
7306: stepName = "doc.Models.AddBaseTab"
7307: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7308: stepName = "helpers.CheckFeature"
7309: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7310: stepName = "helpers.EdgeAt"
7311: edge12 = EdgeAt(model, 0.0, 0.0, 0.001, 2)
7312: stepName = "helpers.EdgeAt"
7313: edge13 = EdgeAt(model, 0.1, 0.0, 0.001, 2)
7314: stepName = "helpers.EdgeAt"
7315: edge14 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
7316: stepName = "helpers.EdgeAt"
7317: edge15 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
7318: stepName = "helpers.BodyVolume"
7319: volume17 = BodyVolume(doc)
7320: stepName = "model.Rounds.Add"
7321: array104 = TypedArray("Edge", New Object() {edge12, edge13, edge14, edge15})
7322: array105 = TypedArray("Double", New Object() {0.003, 0.003, 0.003, 0.003})
7323: round16 = model.Rounds.Add(4, array104, array105)
7324: stepName = "helpers.CheckFeature"
7325: CheckFeature(doc, round16, volume17, "change", "model.Rounds.Add", False)
            Case "S13a"
7327: stepName = "helpers.BasePlane"
7328: plane1 = BasePlane(doc, "XY")
7329: stepName = "doc.ProfileSets.Add"
7330: ps2 = doc.ProfileSets.Add()
7331: stepName = "ps2.Profiles.Add"
7332: profile3 = ps2.Profiles.Add(plane1)
7333: stepName = "profile3.Lines2d.AddBy2Points"
7334: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7335: stepName = "profile3.Lines2d.AddBy2Points"
7336: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7337: stepName = "profile3.Lines2d.AddBy2Points"
7338: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7339: stepName = "profile3.Lines2d.AddBy2Points"
7340: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7341: stepName = "profile3.Relations2d.AddKeypoint"
7342: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7343: stepName = "profile3.Relations2d.AddKeypoint"
7344: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7345: stepName = "profile3.Relations2d.AddKeypoint"
7346: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7347: stepName = "profile3.Relations2d.AddKeypoint"
7348: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7349: stepName = "profile3.Relations2d.AddFix"
7350: profile3.Relations2d.AddFix(line4)
7351: stepName = "profile3.Relations2d.AddFix"
7352: profile3.Relations2d.AddFix(line6)
7353: stepName = "profile3.Dimensions.Constraint"
7354: profile3.Dimensions.Constraint = False
7355: stepName = "profile3.Dimensions.AddLength"
7356: dimension8 = profile3.Dimensions.AddLength(line4)
7357: stepName = "profile3.Dimensions.AddLength"
7358: dimension9 = profile3.Dimensions.AddLength(line5)
7359: stepName = "profile3.End"
7360: validation10 = profile3.[End](12)
7361: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7362: stepName = "profile3.Visible"
7363: profile3.Visible = False
7364: stepName = "doc.SetGlobalParameter"
7365: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7366: stepName = "doc.SetGlobalParameter"
7367: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7368: stepName = "doc.SetGlobalParameter"
7369: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7370: stepName = "helpers.BodyVolume"
7371: volume11 = BodyVolume(doc)
7372: stepName = "doc.Models.AddBaseTab"
7373: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7374: stepName = "helpers.CheckFeature"
7375: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7376: stepName = "helpers.FaceAt"
7377: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
7378: stepName = "doc.RefPlanes.AddParallelByDistance"
7379: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7380: stepName = "doc.ProfileSets.Add"
7381: ps14 = doc.ProfileSets.Add()
7382: stepName = "ps14.Profiles.Add"
7383: profile15 = ps14.Profiles.Add(plane13)
7384: stepName = "profile15.Holes2d.Add"
7385: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
7386: stepName = "profile15.End"
7387: validation17 = profile15.[End](1)
7388: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
7389: stepName = "profile15.Visible"
7390: profile15.Visible = False
7391: stepName = "doc.HoleDataCollection.Add"
7392: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
7393: stepName = "helpers.BodyVolume"
7394: volume20 = BodyVolume(doc)
7395: stepName = "model.Holes.AddThroughAll"
7396: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
7397: stepName = "helpers.CheckFeature"
7398: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
            Case "S13b"
7400: stepName = "helpers.BasePlane"
7401: plane1 = BasePlane(doc, "XY")
7402: stepName = "doc.ProfileSets.Add"
7403: ps2 = doc.ProfileSets.Add()
7404: stepName = "ps2.Profiles.Add"
7405: profile3 = ps2.Profiles.Add(plane1)
7406: stepName = "profile3.Lines2d.AddBy2Points"
7407: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7408: stepName = "profile3.Lines2d.AddBy2Points"
7409: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7410: stepName = "profile3.Lines2d.AddBy2Points"
7411: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7412: stepName = "profile3.Lines2d.AddBy2Points"
7413: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7414: stepName = "profile3.Relations2d.AddKeypoint"
7415: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7416: stepName = "profile3.Relations2d.AddKeypoint"
7417: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7418: stepName = "profile3.Relations2d.AddKeypoint"
7419: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7420: stepName = "profile3.Relations2d.AddKeypoint"
7421: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7422: stepName = "profile3.Relations2d.AddFix"
7423: profile3.Relations2d.AddFix(line4)
7424: stepName = "profile3.Relations2d.AddFix"
7425: profile3.Relations2d.AddFix(line6)
7426: stepName = "profile3.Dimensions.Constraint"
7427: profile3.Dimensions.Constraint = False
7428: stepName = "profile3.Dimensions.AddLength"
7429: dimension8 = profile3.Dimensions.AddLength(line4)
7430: stepName = "profile3.Dimensions.AddLength"
7431: dimension9 = profile3.Dimensions.AddLength(line5)
7432: stepName = "profile3.End"
7433: validation10 = profile3.[End](12)
7434: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7435: stepName = "profile3.Visible"
7436: profile3.Visible = False
7437: stepName = "doc.SetGlobalParameter"
7438: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7439: stepName = "doc.SetGlobalParameter"
7440: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7441: stepName = "doc.SetGlobalParameter"
7442: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7443: stepName = "helpers.BodyVolume"
7444: volume11 = BodyVolume(doc)
7445: stepName = "doc.Models.AddBaseTab"
7446: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7447: stepName = "helpers.CheckFeature"
7448: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7449: stepName = "helpers.FaceAt"
7450: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
7451: stepName = "doc.RefPlanes.AddParallelByDistance"
7452: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7453: stepName = "doc.ProfileSets.Add"
7454: ps14 = doc.ProfileSets.Add()
7455: stepName = "ps14.Profiles.Add"
7456: profile15 = ps14.Profiles.Add(plane13)
7457: stepName = "profile15.Holes2d.Add"
7458: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
7459: stepName = "profile15.End"
7460: validation17 = profile15.[End](1)
7461: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
7462: stepName = "profile15.Visible"
7463: profile15.Visible = False
7464: stepName = "doc.HoleDataCollection.Add"
7465: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
7466: stepName = "helpers.BodyVolume"
7467: volume20 = BodyVolume(doc)
7468: stepName = "model.Holes.AddThroughAll"
7469: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
7470: stepName = "helpers.CheckFeature"
7471: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
7472: stepName = "helpers.BasePlane"
7473: plane21 = BasePlane(doc, "XY")
7474: stepName = "helpers.BodyVolume"
7475: volume23 = BodyVolume(doc)
7476: stepName = "model.Patterns.AddByRectangular"
7477: array106 = TypedArray("Hole", New Object() {hole19})
7478: pattern22 = model.Patterns.AddByRectangular(1, array106, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
7479: stepName = "helpers.CheckFeature"
7480: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
            Case "S13c"
7482: stepName = "helpers.BasePlane"
7483: plane1 = BasePlane(doc, "XY")
7484: stepName = "doc.ProfileSets.Add"
7485: ps2 = doc.ProfileSets.Add()
7486: stepName = "ps2.Profiles.Add"
7487: profile3 = ps2.Profiles.Add(plane1)
7488: stepName = "profile3.Lines2d.AddBy2Points"
7489: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7490: stepName = "profile3.Lines2d.AddBy2Points"
7491: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7492: stepName = "profile3.Lines2d.AddBy2Points"
7493: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7494: stepName = "profile3.Lines2d.AddBy2Points"
7495: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7496: stepName = "profile3.Relations2d.AddKeypoint"
7497: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7498: stepName = "profile3.Relations2d.AddKeypoint"
7499: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7500: stepName = "profile3.Relations2d.AddKeypoint"
7501: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7502: stepName = "profile3.Relations2d.AddKeypoint"
7503: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7504: stepName = "profile3.Relations2d.AddFix"
7505: profile3.Relations2d.AddFix(line4)
7506: stepName = "profile3.Relations2d.AddFix"
7507: profile3.Relations2d.AddFix(line6)
7508: stepName = "profile3.Dimensions.Constraint"
7509: profile3.Dimensions.Constraint = False
7510: stepName = "profile3.Dimensions.AddLength"
7511: dimension8 = profile3.Dimensions.AddLength(line4)
7512: stepName = "profile3.Dimensions.AddLength"
7513: dimension9 = profile3.Dimensions.AddLength(line5)
7514: stepName = "profile3.End"
7515: validation10 = profile3.[End](12)
7516: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7517: stepName = "profile3.Visible"
7518: profile3.Visible = False
7519: stepName = "doc.SetGlobalParameter"
7520: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7521: stepName = "doc.SetGlobalParameter"
7522: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7523: stepName = "doc.SetGlobalParameter"
7524: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7525: stepName = "helpers.BodyVolume"
7526: volume11 = BodyVolume(doc)
7527: stepName = "doc.Models.AddBaseTab"
7528: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7529: stepName = "helpers.CheckFeature"
7530: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7531: stepName = "helpers.FaceAt"
7532: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
7533: stepName = "doc.RefPlanes.AddParallelByDistance"
7534: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7535: stepName = "doc.ProfileSets.Add"
7536: ps14 = doc.ProfileSets.Add()
7537: stepName = "ps14.Profiles.Add"
7538: profile15 = ps14.Profiles.Add(plane13)
7539: stepName = "profile15.Holes2d.Add"
7540: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
7541: stepName = "profile15.End"
7542: validation17 = profile15.[End](1)
7543: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
7544: stepName = "profile15.Visible"
7545: profile15.Visible = False
7546: stepName = "doc.HoleDataCollection.Add"
7547: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
7548: stepName = "helpers.BodyVolume"
7549: volume20 = BodyVolume(doc)
7550: stepName = "model.Holes.AddThroughAll"
7551: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
7552: stepName = "helpers.CheckFeature"
7553: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
7554: stepName = "helpers.BasePlane"
7555: plane21 = BasePlane(doc, "XY")
7556: stepName = "helpers.BodyVolume"
7557: volume23 = BodyVolume(doc)
7558: stepName = "model.Patterns.AddByRectangular"
7559: array107 = TypedArray("Hole", New Object() {hole19})
7560: pattern22 = model.Patterns.AddByRectangular(1, array107, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
7561: stepName = "helpers.CheckFeature"
7562: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
7563: stepName = "helpers.BasePlane"
7564: plane24 = BasePlane(doc, "YZ")
7565: stepName = "doc.RefPlanes.AddParallelByDistance"
7566: plane25 = doc.RefPlanes.AddParallelByDistance(plane24, 0.05, PlaneSide(plane24, 0, 2))
7567: stepName = "helpers.BasePlane"
7568: plane26 = BasePlane(doc, "YZ")
7569: stepName = "doc.RefPlanes.AddParallelByDistance"
7570: plane27 = doc.RefPlanes.AddParallelByDistance(plane26, 0.05, PlaneSide(plane26, 0, 2))
7571: stepName = "helpers.BodyVolume"
7572: volume29 = BodyVolume(doc)
7573: stepName = "model.MirrorCopies.Add"
7574: array108 = TypedArray("Object", New Object() {hole19, pattern22})
7575: mirror28 = model.MirrorCopies.Add(plane27, 2, array108)
7576: stepName = "helpers.CheckFeature"
7577: CheckFeature(doc, mirror28, volume29, "change", "model.MirrorCopies.Add", False)
            Case "S13d"
7579: stepName = "helpers.BasePlane"
7580: plane1 = BasePlane(doc, "XY")
7581: stepName = "doc.ProfileSets.Add"
7582: ps2 = doc.ProfileSets.Add()
7583: stepName = "ps2.Profiles.Add"
7584: profile3 = ps2.Profiles.Add(plane1)
7585: stepName = "profile3.Lines2d.AddBy2Points"
7586: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7587: stepName = "profile3.Lines2d.AddBy2Points"
7588: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7589: stepName = "profile3.Lines2d.AddBy2Points"
7590: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7591: stepName = "profile3.Lines2d.AddBy2Points"
7592: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7593: stepName = "profile3.Relations2d.AddKeypoint"
7594: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7595: stepName = "profile3.Relations2d.AddKeypoint"
7596: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7597: stepName = "profile3.Relations2d.AddKeypoint"
7598: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7599: stepName = "profile3.Relations2d.AddKeypoint"
7600: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7601: stepName = "profile3.Relations2d.AddFix"
7602: profile3.Relations2d.AddFix(line4)
7603: stepName = "profile3.Relations2d.AddFix"
7604: profile3.Relations2d.AddFix(line6)
7605: stepName = "profile3.Dimensions.Constraint"
7606: profile3.Dimensions.Constraint = False
7607: stepName = "profile3.Dimensions.AddLength"
7608: dimension8 = profile3.Dimensions.AddLength(line4)
7609: stepName = "profile3.Dimensions.AddLength"
7610: dimension9 = profile3.Dimensions.AddLength(line5)
7611: stepName = "profile3.End"
7612: validation10 = profile3.[End](12)
7613: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7614: stepName = "profile3.Visible"
7615: profile3.Visible = False
7616: stepName = "doc.SetGlobalParameter"
7617: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7618: stepName = "doc.SetGlobalParameter"
7619: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7620: stepName = "doc.SetGlobalParameter"
7621: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7622: stepName = "helpers.BodyVolume"
7623: volume11 = BodyVolume(doc)
7624: stepName = "doc.Models.AddBaseTab"
7625: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7626: stepName = "helpers.CheckFeature"
7627: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7628: stepName = "helpers.FaceAt"
7629: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
7630: stepName = "doc.RefPlanes.AddParallelByDistance"
7631: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7632: stepName = "doc.ProfileSets.Add"
7633: ps14 = doc.ProfileSets.Add()
7634: stepName = "ps14.Profiles.Add"
7635: profile15 = ps14.Profiles.Add(plane13)
7636: stepName = "profile15.Holes2d.Add"
7637: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
7638: stepName = "profile15.End"
7639: validation17 = profile15.[End](1)
7640: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
7641: stepName = "profile15.Visible"
7642: profile15.Visible = False
7643: stepName = "doc.HoleDataCollection.Add"
7644: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
7645: stepName = "helpers.BodyVolume"
7646: volume20 = BodyVolume(doc)
7647: stepName = "model.Holes.AddThroughAll"
7648: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
7649: stepName = "helpers.CheckFeature"
7650: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
7651: stepName = "helpers.BasePlane"
7652: plane21 = BasePlane(doc, "XY")
7653: stepName = "helpers.BodyVolume"
7654: volume23 = BodyVolume(doc)
7655: stepName = "model.Patterns.AddByRectangular"
7656: array109 = TypedArray("Hole", New Object() {hole19})
7657: pattern22 = model.Patterns.AddByRectangular(1, array109, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
7658: stepName = "helpers.CheckFeature"
7659: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
7660: stepName = "helpers.BasePlane"
7661: plane24 = BasePlane(doc, "YZ")
7662: stepName = "doc.RefPlanes.AddParallelByDistance"
7663: plane25 = doc.RefPlanes.AddParallelByDistance(plane24, 0.05, PlaneSide(plane24, 0, 2))
7664: stepName = "helpers.BasePlane"
7665: plane26 = BasePlane(doc, "YZ")
7666: stepName = "doc.RefPlanes.AddParallelByDistance"
7667: plane27 = doc.RefPlanes.AddParallelByDistance(plane26, 0.05, PlaneSide(plane26, 0, 2))
7668: stepName = "helpers.BodyVolume"
7669: volume29 = BodyVolume(doc)
7670: stepName = "model.MirrorCopies.Add"
7671: array110 = TypedArray("Object", New Object() {hole19, pattern22})
7672: mirror28 = model.MirrorCopies.Add(plane27, 2, array110)
7673: stepName = "helpers.CheckFeature"
7674: CheckFeature(doc, mirror28, volume29, "change", "model.MirrorCopies.Add", False)
7675: stepName = "helpers.MakeFlatPattern"
7676: MakeFlatPattern(doc, model)
            Case "A01a"
7678: stepName = "helpers.Dependency"
7679: filename1 = Dependency("P01a")
7680: stepName = "doc.Occurrences.AddByFilename"
7681: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7682: stepName = "helpers.ClearInitialRelations"
7683: ClearInitialRelations(occurrence2)
7684: stepName = "occurrence2.PutTransform"
7685: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7686: stepName = "doc.Relations3d.AddGround"
7687: ground3 = doc.Relations3d.AddGround(occurrence2)
7688: stepName = "helpers.Dependency"
7689: filename4 = Dependency("P02a")
7690: stepName = "doc.Occurrences.AddByFilename"
7691: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7692: stepName = "helpers.ClearInitialRelations"
7693: ClearInitialRelations(occurrence5)
7694: stepName = "occurrence5.PutTransform"
7695: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7696: stepName = "helpers.CheckAssembly"
7697: CheckAssembly(doc, 2, 1, 0)
            Case "A01b"
7699: stepName = "helpers.Dependency"
7700: filename1 = Dependency("P01a")
7701: stepName = "doc.Occurrences.AddByFilename"
7702: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7703: stepName = "helpers.ClearInitialRelations"
7704: ClearInitialRelations(occurrence2)
7705: stepName = "occurrence2.PutTransform"
7706: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7707: stepName = "doc.Relations3d.AddGround"
7708: ground3 = doc.Relations3d.AddGround(occurrence2)
7709: stepName = "helpers.Dependency"
7710: filename4 = Dependency("P02a")
7711: stepName = "doc.Occurrences.AddByFilename"
7712: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7713: stepName = "helpers.ClearInitialRelations"
7714: ClearInitialRelations(occurrence5)
7715: stepName = "occurrence5.PutTransform"
7716: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7717: stepName = "ground3.Delete"
7718: ground3.Delete()
7719: stepName = "helpers.CheckAssembly"
7720: CheckAssembly(doc, 2, 0, 0)
            Case "A01c"
7722: stepName = "helpers.Dependency"
7723: filename1 = Dependency("P01a")
7724: stepName = "doc.Occurrences.AddByFilename"
7725: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7726: stepName = "helpers.ClearInitialRelations"
7727: ClearInitialRelations(occurrence2)
7728: stepName = "occurrence2.PutTransform"
7729: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7730: stepName = "doc.Relations3d.AddGround"
7731: ground3 = doc.Relations3d.AddGround(occurrence2)
7732: stepName = "helpers.Dependency"
7733: filename4 = Dependency("P02a")
7734: stepName = "doc.Occurrences.AddByFilename"
7735: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7736: stepName = "helpers.ClearInitialRelations"
7737: ClearInitialRelations(occurrence5)
7738: stepName = "occurrence5.PutTransform"
7739: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7740: stepName = "doc.Relations3d.AddGround"
7741: ground6 = doc.Relations3d.AddGround(occurrence5)
7742: stepName = "helpers.CheckAssembly"
7743: CheckAssembly(doc, 2, 2, 0)
            Case "A01d"
7745: stepName = "helpers.Dependency"
7746: filename1 = Dependency("P01a")
7747: stepName = "doc.Occurrences.AddByFilename"
7748: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7749: stepName = "helpers.ClearInitialRelations"
7750: ClearInitialRelations(occurrence2)
7751: stepName = "occurrence2.PutTransform"
7752: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7753: stepName = "doc.Relations3d.AddGround"
7754: ground3 = doc.Relations3d.AddGround(occurrence2)
7755: stepName = "helpers.Dependency"
7756: filename4 = Dependency("P02a")
7757: stepName = "doc.Occurrences.AddByFilename"
7758: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7759: stepName = "helpers.ClearInitialRelations"
7760: ClearInitialRelations(occurrence5)
7761: stepName = "occurrence5.PutTransform"
7762: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7763: stepName = "occurrence5.Visible"
7764: occurrence5.Visible = False
7765: stepName = "helpers.CheckAssembly"
7766: CheckAssembly(doc, 2, 1, 0)
            Case "A01e"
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
7786: stepName = "helpers.SuppressOccurrence"
7787: SuppressOccurrence(occurrence5, True)
7788: stepName = "helpers.CheckAssembly"
7789: CheckAssembly(doc, 1, 1, 0)
            Case "A02a"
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
7809: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7810: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7811: stepName = "helpers.FaceAt"
7812: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
7813: stepName = "doc.CreateReference"
7814: reference8 = doc.CreateReference(occurrence5, face7)
7815: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7816: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7817: stepName = "helpers.FaceAt"
7818: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
7819: stepName = "doc.CreateReference"
7820: reference11 = doc.CreateReference(occurrence2, face10)
7821: stepName = "doc.Relations3d.AddPlanar"
7822: array111 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
7823: array112 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
7824: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array111, array112)
7825: stepName = "relation12.FixedOffset"
7826: relation12.FixedOffset = True
7827: stepName = "relation12.Offset"
7828: relation12.Offset = 0.0
7829: stepName = "relation12.NormalsAligned"
7830: relation12.NormalsAligned = False
7831: stepName = "helpers.CheckJoint"
7832: CheckJoint(relation12, "planar", 0.0, 0.0, False)
7833: stepName = "helpers.CheckAssembly"
7834: CheckAssembly(doc, 2, 2, 1)
            Case "A02b"
7836: stepName = "helpers.Dependency"
7837: filename1 = Dependency("P01a")
7838: stepName = "doc.Occurrences.AddByFilename"
7839: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7840: stepName = "helpers.ClearInitialRelations"
7841: ClearInitialRelations(occurrence2)
7842: stepName = "occurrence2.PutTransform"
7843: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7844: stepName = "doc.Relations3d.AddGround"
7845: ground3 = doc.Relations3d.AddGround(occurrence2)
7846: stepName = "helpers.Dependency"
7847: filename4 = Dependency("P02a")
7848: stepName = "doc.Occurrences.AddByFilename"
7849: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7850: stepName = "helpers.ClearInitialRelations"
7851: ClearInitialRelations(occurrence5)
7852: stepName = "occurrence5.PutTransform"
7853: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7854: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7855: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7856: stepName = "helpers.FaceAt"
7857: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
7858: stepName = "doc.CreateReference"
7859: reference8 = doc.CreateReference(occurrence5, face7)
7860: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7861: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7862: stepName = "helpers.FaceAt"
7863: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
7864: stepName = "doc.CreateReference"
7865: reference11 = doc.CreateReference(occurrence2, face10)
7866: stepName = "doc.Relations3d.AddPlanar"
7867: array113 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
7868: array114 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
7869: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array113, array114)
7870: stepName = "relation12.FixedOffset"
7871: relation12.FixedOffset = True
7872: stepName = "relation12.Offset"
7873: relation12.Offset = 0.005
7874: stepName = "relation12.NormalsAligned"
7875: relation12.NormalsAligned = False
7876: stepName = "helpers.CheckJoint"
7877: CheckJoint(relation12, "planar", 0.005, 0.0, False)
7878: stepName = "helpers.CheckAssembly"
7879: CheckAssembly(doc, 2, 2, 1)
            Case "A03a"
7881: stepName = "helpers.Dependency"
7882: filename1 = Dependency("P01a")
7883: stepName = "doc.Occurrences.AddByFilename"
7884: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7885: stepName = "helpers.ClearInitialRelations"
7886: ClearInitialRelations(occurrence2)
7887: stepName = "occurrence2.PutTransform"
7888: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7889: stepName = "doc.Relations3d.AddGround"
7890: ground3 = doc.Relations3d.AddGround(occurrence2)
7891: stepName = "helpers.Dependency"
7892: filename4 = Dependency("P02a")
7893: stepName = "doc.Occurrences.AddByFilename"
7894: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7895: stepName = "helpers.ClearInitialRelations"
7896: ClearInitialRelations(occurrence5)
7897: stepName = "occurrence5.PutTransform"
7898: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7899: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7900: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7901: stepName = "helpers.FaceAt"
7902: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
7903: stepName = "doc.CreateReference"
7904: reference8 = doc.CreateReference(occurrence5, face7)
7905: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7906: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7907: stepName = "helpers.FaceAt"
7908: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
7909: stepName = "doc.CreateReference"
7910: reference11 = doc.CreateReference(occurrence2, face10)
7911: stepName = "doc.Relations3d.AddPlanar"
7912: array115 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
7913: array116 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
7914: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array115, array116)
7915: stepName = "relation12.FixedOffset"
7916: relation12.FixedOffset = True
7917: stepName = "relation12.Offset"
7918: relation12.Offset = 0.0
7919: stepName = "relation12.NormalsAligned"
7920: relation12.NormalsAligned = True
7921: stepName = "helpers.CheckJoint"
7922: CheckJoint(relation12, "planar", 0.0, 0.0, True)
7923: stepName = "helpers.CheckAssembly"
7924: CheckAssembly(doc, 2, 2, 1)
            Case "A03b"
7926: stepName = "helpers.Dependency"
7927: filename1 = Dependency("P01a")
7928: stepName = "doc.Occurrences.AddByFilename"
7929: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7930: stepName = "helpers.ClearInitialRelations"
7931: ClearInitialRelations(occurrence2)
7932: stepName = "occurrence2.PutTransform"
7933: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7934: stepName = "doc.Relations3d.AddGround"
7935: ground3 = doc.Relations3d.AddGround(occurrence2)
7936: stepName = "helpers.Dependency"
7937: filename4 = Dependency("P02a")
7938: stepName = "doc.Occurrences.AddByFilename"
7939: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7940: stepName = "helpers.ClearInitialRelations"
7941: ClearInitialRelations(occurrence5)
7942: stepName = "occurrence5.PutTransform"
7943: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7944: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7945: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7946: stepName = "helpers.FaceAt"
7947: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
7948: stepName = "doc.CreateReference"
7949: reference8 = doc.CreateReference(occurrence5, face7)
7950: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7951: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7952: stepName = "helpers.FaceAt"
7953: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
7954: stepName = "doc.CreateReference"
7955: reference11 = doc.CreateReference(occurrence2, face10)
7956: stepName = "doc.Relations3d.AddPlanar"
7957: array117 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
7958: array118 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
7959: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array117, array118)
7960: stepName = "relation12.FixedOffset"
7961: relation12.FixedOffset = True
7962: stepName = "relation12.Offset"
7963: relation12.Offset = 0.005
7964: stepName = "relation12.NormalsAligned"
7965: relation12.NormalsAligned = True
7966: stepName = "helpers.CheckJoint"
7967: CheckJoint(relation12, "planar", 0.005, 0.0, True)
7968: stepName = "helpers.CheckAssembly"
7969: CheckAssembly(doc, 2, 2, 1)
            Case "A04a"
7971: stepName = "helpers.Dependency"
7972: filename1 = Dependency("P01a")
7973: stepName = "doc.Occurrences.AddByFilename"
7974: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7975: stepName = "helpers.ClearInitialRelations"
7976: ClearInitialRelations(occurrence2)
7977: stepName = "occurrence2.PutTransform"
7978: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7979: stepName = "doc.Relations3d.AddGround"
7980: ground3 = doc.Relations3d.AddGround(occurrence2)
7981: stepName = "helpers.Dependency"
7982: filename4 = Dependency("P02a")
7983: stepName = "doc.Occurrences.AddByFilename"
7984: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7985: stepName = "helpers.ClearInitialRelations"
7986: ClearInitialRelations(occurrence5)
7987: stepName = "occurrence5.PutTransform"
7988: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7989: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7990: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
7991: stepName = "helpers.FaceAt"
7992: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
7993: stepName = "doc.CreateReference"
7994: reference8 = doc.CreateReference(occurrence2, face7)
7995: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7996: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
7997: stepName = "helpers.FaceAt"
7998: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
7999: stepName = "doc.CreateReference"
8000: reference11 = doc.CreateReference(occurrence5, face10)
8001: stepName = "doc.Relations3d.AddAngular"
8002: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, occurrence2, occurrence5, 0.5235987755982988, True, True, True)
8003: stepName = "helpers.CheckJoint"
8004: CheckJoint(relation12, "angular", 0.0, 0.5235987755982988, False)
8005: stepName = "helpers.CheckAssembly"
8006: CheckAssembly(doc, 2, 2, 1)
            Case "A04b"
8008: stepName = "helpers.Dependency"
8009: filename1 = Dependency("P01a")
8010: stepName = "doc.Occurrences.AddByFilename"
8011: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8012: stepName = "helpers.ClearInitialRelations"
8013: ClearInitialRelations(occurrence2)
8014: stepName = "occurrence2.PutTransform"
8015: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8016: stepName = "doc.Relations3d.AddGround"
8017: ground3 = doc.Relations3d.AddGround(occurrence2)
8018: stepName = "helpers.Dependency"
8019: filename4 = Dependency("P02a")
8020: stepName = "doc.Occurrences.AddByFilename"
8021: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8022: stepName = "helpers.ClearInitialRelations"
8023: ClearInitialRelations(occurrence5)
8024: stepName = "occurrence5.PutTransform"
8025: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8026: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8027: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
8028: stepName = "helpers.FaceAt"
8029: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
8030: stepName = "doc.CreateReference"
8031: reference8 = doc.CreateReference(occurrence2, face7)
8032: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8033: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
8034: stepName = "helpers.FaceAt"
8035: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
8036: stepName = "doc.CreateReference"
8037: reference11 = doc.CreateReference(occurrence5, face10)
8038: stepName = "doc.Relations3d.AddAngular"
8039: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, occurrence2, occurrence5, 0.7853981633974483, True, True, True)
8040: stepName = "helpers.CheckJoint"
8041: CheckJoint(relation12, "angular", 0.0, 0.7853981633974483, False)
8042: stepName = "helpers.CheckAssembly"
8043: CheckAssembly(doc, 2, 2, 1)
            Case "A05a"
8045: stepName = "helpers.Dependency"
8046: filename1 = Dependency("P03a")
8047: stepName = "doc.Occurrences.AddByFilename"
8048: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8049: stepName = "helpers.ClearInitialRelations"
8050: ClearInitialRelations(occurrence2)
8051: stepName = "occurrence2.PutTransform"
8052: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8053: stepName = "doc.Relations3d.AddGround"
8054: ground3 = doc.Relations3d.AddGround(occurrence2)
8055: stepName = "helpers.Dependency"
8056: filename4 = Dependency("P16a")
8057: stepName = "doc.Occurrences.AddByFilename"
8058: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8059: stepName = "helpers.ClearInitialRelations"
8060: ClearInitialRelations(occurrence5)
8061: stepName = "occurrence5.PutTransform"
8062: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8063: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8064: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8065: stepName = "helpers.CurvedEdgeAt"
8066: edge7 = CurvedEdgeAt(componentmodel6, 0.0025, 0.0, 0.0, 0, 1, 0)
8067: stepName = "doc.CreateReference"
8068: reference8 = doc.CreateReference(occurrence5, edge7)
8069: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8070: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8071: stepName = "helpers.CurvedEdgeAt"
8072: edge10 = CurvedEdgeAt(componentmodel9, 0.0025, 0.0, 0.01, 0, 1, 0)
8073: stepName = "doc.CreateReference"
8074: reference11 = doc.CreateReference(occurrence2, edge10)
8075: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8076: componentmodel12 = occurrence5.OccurrenceDocument.Models.Item(1)
8077: stepName = "helpers.FaceAt"
8078: face13 = FaceAt(componentmodel12, 0.0025, 0.0, 0.0, 1, 0, 0)
8079: stepName = "doc.CreateReference"
8080: reference14 = doc.CreateReference(occurrence5, face13)
8081: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8082: componentmodel15 = occurrence2.OccurrenceDocument.Models.Item(1)
8083: stepName = "helpers.FaceAt"
8084: face16 = FaceAt(componentmodel15, 0.0025, 0.0, 0.01, -1, 0, 0)
8085: stepName = "doc.CreateReference"
8086: reference17 = doc.CreateReference(occurrence2, face16)
8087: stepName = "doc.Relations3d.AddAxial"
8088: axial18 = doc.Relations3d.AddAxial(reference14, reference17, False)
8089: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8090: componentmodel19 = occurrence5.OccurrenceDocument.Models.Item(1)
8091: stepName = "helpers.FaceAt"
8092: face20 = FaceAt(componentmodel19, 0.0025, 0.0, 0.0, 0, 0, -1)
8093: stepName = "doc.CreateReference"
8094: reference21 = doc.CreateReference(occurrence5, face20)
8095: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8096: componentmodel22 = occurrence2.OccurrenceDocument.Models.Item(1)
8097: stepName = "helpers.FaceAt"
8098: face23 = FaceAt(componentmodel22, 0.0025, 0.0, 0.01, 0, 0, 1)
8099: stepName = "doc.CreateReference"
8100: reference24 = doc.CreateReference(occurrence2, face23)
8101: stepName = "doc.Relations3d.AddPlanar"
8102: array119 = TypedArray("Double", New Object() {0.0025, 0.0, 0.0})
8103: array120 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
8104: relation25 = doc.Relations3d.AddPlanar(reference21, reference24, False, array119, array120)
8105: stepName = "relation25.FixedOffset"
8106: relation25.FixedOffset = True
8107: stepName = "relation25.Offset"
8108: relation25.Offset = 0.0
8109: stepName = "relation25.NormalsAligned"
8110: relation25.NormalsAligned = False
8111: stepName = "helpers.CheckJoint"
8112: CheckJoint(axial18, "axial", 0.0, 0.0, False)
8113: stepName = "helpers.CheckJoint"
8114: CheckJoint(relation25, "planar", 0.0, 0.0, False)
8115: stepName = "helpers.CheckAssembly"
8116: CheckAssembly(doc, 2, 3, 2)
            Case "A05b"
8118: stepName = "helpers.Dependency"
8119: filename1 = Dependency("P03a")
8120: stepName = "doc.Occurrences.AddByFilename"
8121: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8122: stepName = "helpers.ClearInitialRelations"
8123: ClearInitialRelations(occurrence2)
8124: stepName = "occurrence2.PutTransform"
8125: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8126: stepName = "doc.Relations3d.AddGround"
8127: ground3 = doc.Relations3d.AddGround(occurrence2)
8128: stepName = "helpers.Dependency"
8129: filename4 = Dependency("P16a")
8130: stepName = "doc.Occurrences.AddByFilename"
8131: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8132: stepName = "helpers.ClearInitialRelations"
8133: ClearInitialRelations(occurrence5)
8134: stepName = "occurrence5.PutTransform"
8135: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8136: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8137: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8138: stepName = "helpers.CurvedEdgeAt"
8139: edge7 = CurvedEdgeAt(componentmodel6, 0.0025, 0.0, 0.0, 0, 1, 0)
8140: stepName = "doc.CreateReference"
8141: reference8 = doc.CreateReference(occurrence5, edge7)
8142: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8143: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8144: stepName = "helpers.CurvedEdgeAt"
8145: edge10 = CurvedEdgeAt(componentmodel9, 0.0025, 0.0, 0.01, 0, 1, 0)
8146: stepName = "doc.CreateReference"
8147: reference11 = doc.CreateReference(occurrence2, edge10)
8148: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8149: componentmodel12 = occurrence5.OccurrenceDocument.Models.Item(1)
8150: stepName = "helpers.FaceAt"
8151: face13 = FaceAt(componentmodel12, 0.0025, 0.0, 0.0, 1, 0, 0)
8152: stepName = "doc.CreateReference"
8153: reference14 = doc.CreateReference(occurrence5, face13)
8154: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8155: componentmodel15 = occurrence2.OccurrenceDocument.Models.Item(1)
8156: stepName = "helpers.FaceAt"
8157: face16 = FaceAt(componentmodel15, 0.0025, 0.0, 0.01, -1, 0, 0)
8158: stepName = "doc.CreateReference"
8159: reference17 = doc.CreateReference(occurrence2, face16)
8160: stepName = "doc.Relations3d.AddAxial"
8161: axial18 = doc.Relations3d.AddAxial(reference14, reference17, False)
8162: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8163: componentmodel19 = occurrence5.OccurrenceDocument.Models.Item(1)
8164: stepName = "helpers.FaceAt"
8165: face20 = FaceAt(componentmodel19, 0.0025, 0.0, 0.0, 0, 0, -1)
8166: stepName = "doc.CreateReference"
8167: reference21 = doc.CreateReference(occurrence5, face20)
8168: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8169: componentmodel22 = occurrence2.OccurrenceDocument.Models.Item(1)
8170: stepName = "helpers.FaceAt"
8171: face23 = FaceAt(componentmodel22, 0.0025, 0.0, 0.01, 0, 0, 1)
8172: stepName = "doc.CreateReference"
8173: reference24 = doc.CreateReference(occurrence2, face23)
8174: stepName = "doc.Relations3d.AddPlanar"
8175: array121 = TypedArray("Double", New Object() {0.0025, 0.0, 0.0})
8176: array122 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
8177: relation25 = doc.Relations3d.AddPlanar(reference21, reference24, False, array121, array122)
8178: stepName = "relation25.FixedOffset"
8179: relation25.FixedOffset = True
8180: stepName = "relation25.Offset"
8181: relation25.Offset = 0.002
8182: stepName = "relation25.NormalsAligned"
8183: relation25.NormalsAligned = False
8184: stepName = "helpers.CheckJoint"
8185: CheckJoint(axial18, "axial", 0.0, 0.0, False)
8186: stepName = "helpers.CheckJoint"
8187: CheckJoint(relation25, "planar", 0.002, 0.0, False)
8188: stepName = "helpers.CheckAssembly"
8189: CheckAssembly(doc, 2, 3, 2)
            Case "A06a"
8191: stepName = "helpers.Dependency"
8192: filename1 = Dependency("P01a")
8193: stepName = "doc.Occurrences.AddByFilename"
8194: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8195: stepName = "helpers.ClearInitialRelations"
8196: ClearInitialRelations(occurrence2)
8197: stepName = "occurrence2.PutTransform"
8198: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8199: stepName = "doc.Relations3d.AddGround"
8200: ground3 = doc.Relations3d.AddGround(occurrence2)
8201: stepName = "helpers.Dependency"
8202: filename4 = Dependency("P16a")
8203: stepName = "doc.Occurrences.AddByFilename"
8204: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8205: stepName = "helpers.ClearInitialRelations"
8206: ClearInitialRelations(occurrence5)
8207: stepName = "occurrence5.PutTransform"
8208: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8209: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8210: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8211: stepName = "helpers.FaceAt"
8212: face7 = FaceAt(componentmodel6, 0.0025, 0.0, 0.01, 1, 0, 0)
8213: stepName = "doc.CreateReference"
8214: reference8 = doc.CreateReference(occurrence5, face7)
8215: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8216: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8217: stepName = "helpers.FaceAt"
8218: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8219: stepName = "doc.CreateReference"
8220: reference11 = doc.CreateReference(occurrence2, face10)
8221: stepName = "doc.Relations3d.AddTangent"
8222: array123 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
8223: array124 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8224: relation12 = doc.Relations3d.AddTangent(reference8, reference11, array123, array124, 0.0, True)
8225: stepName = "helpers.CheckJoint"
8226: CheckJoint(relation12, "tangent", 0.0, 0.0, False)
8227: stepName = "helpers.CheckAssembly"
8228: CheckAssembly(doc, 2, 2, 1)
            Case "A06b"
8230: stepName = "helpers.Dependency"
8231: filename1 = Dependency("P01a")
8232: stepName = "doc.Occurrences.AddByFilename"
8233: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8234: stepName = "helpers.ClearInitialRelations"
8235: ClearInitialRelations(occurrence2)
8236: stepName = "occurrence2.PutTransform"
8237: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8238: stepName = "doc.Relations3d.AddGround"
8239: ground3 = doc.Relations3d.AddGround(occurrence2)
8240: stepName = "helpers.Dependency"
8241: filename4 = Dependency("P16a")
8242: stepName = "doc.Occurrences.AddByFilename"
8243: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8244: stepName = "helpers.ClearInitialRelations"
8245: ClearInitialRelations(occurrence5)
8246: stepName = "occurrence5.PutTransform"
8247: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8248: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8249: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8250: stepName = "helpers.FaceAt"
8251: face7 = FaceAt(componentmodel6, 0.0025, 0.0, 0.01, 1, 0, 0)
8252: stepName = "doc.CreateReference"
8253: reference8 = doc.CreateReference(occurrence5, face7)
8254: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8255: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8256: stepName = "helpers.FaceAt"
8257: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8258: stepName = "doc.CreateReference"
8259: reference11 = doc.CreateReference(occurrence2, face10)
8260: stepName = "doc.Relations3d.AddTangent"
8261: array125 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
8262: array126 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8263: relation12 = doc.Relations3d.AddTangent(reference8, reference11, array125, array126, 0.0, False)
8264: stepName = "helpers.CheckJoint"
8265: CheckJoint(relation12, "tangent", 0.0, 0.0, False)
8266: stepName = "helpers.CheckAssembly"
8267: CheckAssembly(doc, 2, 2, 1)
            Case "A07a"
8269: stepName = "helpers.Dependency"
8270: filename1 = Dependency("P01a")
8271: stepName = "doc.Occurrences.AddByFilename"
8272: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8273: stepName = "helpers.ClearInitialRelations"
8274: ClearInitialRelations(occurrence2)
8275: stepName = "occurrence2.PutTransform"
8276: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8277: stepName = "doc.Relations3d.AddGround"
8278: ground3 = doc.Relations3d.AddGround(occurrence2)
8279: stepName = "helpers.Dependency"
8280: filename4 = Dependency("P02a")
8281: stepName = "doc.Occurrences.AddByFilename"
8282: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8283: stepName = "helpers.ClearInitialRelations"
8284: ClearInitialRelations(occurrence5)
8285: stepName = "occurrence5.PutTransform"
8286: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8287: stepName = "helpers.PatternOccurrence"
8288: PatternOccurrence(doc, occurrence5, "linear", 3, 0.07, "X")
8289: stepName = "helpers.CheckPlacements"
8290: array127 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 70.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 140.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 210.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8291: CheckPlacements(doc, array127)
8292: stepName = "helpers.CheckDistinctOccurrences"
8293: CheckDistinctOccurrences(doc, 4)
8294: stepName = "helpers.CheckAssembly"
8295: CheckAssembly(doc, -1, 1, 0)
            Case "A07b"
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
8308: filename4 = Dependency("P02a")
8309: stepName = "doc.Occurrences.AddByFilename"
8310: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8311: stepName = "helpers.ClearInitialRelations"
8312: ClearInitialRelations(occurrence5)
8313: stepName = "occurrence5.PutTransform"
8314: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8315: stepName = "helpers.PatternOccurrence"
8316: PatternOccurrence(doc, occurrence5, "linear", 4, 0.07, "X")
8317: stepName = "helpers.CheckPlacements"
8318: array128 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 70.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 140.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 210.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 280.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8319: CheckPlacements(doc, array128)
8320: stepName = "helpers.CheckDistinctOccurrences"
8321: CheckDistinctOccurrences(doc, 5)
8322: stepName = "helpers.CheckAssembly"
8323: CheckAssembly(doc, -1, 1, 0)
            Case "A08a"
8325: stepName = "helpers.Dependency"
8326: filename1 = Dependency("P01a")
8327: stepName = "doc.Occurrences.AddByFilename"
8328: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8329: stepName = "helpers.ClearInitialRelations"
8330: ClearInitialRelations(occurrence2)
8331: stepName = "occurrence2.PutTransform"
8332: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8333: stepName = "doc.Relations3d.AddGround"
8334: ground3 = doc.Relations3d.AddGround(occurrence2)
8335: stepName = "helpers.Dependency"
8336: filename4 = Dependency("P02a")
8337: stepName = "doc.Occurrences.AddByFilename"
8338: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8339: stepName = "helpers.ClearInitialRelations"
8340: ClearInitialRelations(occurrence5)
8341: stepName = "occurrence5.PutTransform"
8342: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8343: stepName = "helpers.AssemblyState"
8344: array129 = TypedArray("Occurrence", New Object() {occurrence5})
8345: AssemblyState(doc, array129, "second", "master", True)
8346: stepName = "helpers.CheckAssembly"
8347: CheckAssembly(doc, 2, 1, 0)
            Case "A08b"
8349: stepName = "helpers.Dependency"
8350: filename1 = Dependency("P01a")
8351: stepName = "doc.Occurrences.AddByFilename"
8352: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8353: stepName = "helpers.ClearInitialRelations"
8354: ClearInitialRelations(occurrence2)
8355: stepName = "occurrence2.PutTransform"
8356: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8357: stepName = "doc.Relations3d.AddGround"
8358: ground3 = doc.Relations3d.AddGround(occurrence2)
8359: stepName = "helpers.Dependency"
8360: filename4 = Dependency("P02a")
8361: stepName = "doc.Occurrences.AddByFilename"
8362: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8363: stepName = "helpers.ClearInitialRelations"
8364: ClearInitialRelations(occurrence5)
8365: stepName = "occurrence5.PutTransform"
8366: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8367: stepName = "helpers.AssemblyState"
8368: array130 = TypedArray("Occurrence", New Object() {occurrence5})
8369: AssemblyState(doc, array130, "second", "second", True)
8370: stepName = "helpers.CheckAssembly"
8371: CheckAssembly(doc, 1, 1, 0)
            Case "A09a"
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
8392: array131 = TypedArray("Occurrence", New Object() {occurrence5})
8393: AssemblyState(doc, array131, "View1", "Default", False)
8394: stepName = "helpers.CheckAssembly"
8395: CheckAssembly(doc, 2, 1, 0)
            Case "A09b"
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
8416: array132 = TypedArray("Occurrence", New Object() {occurrence5})
8417: AssemblyState(doc, array132, "View1", "View1", False)
8418: stepName = "helpers.CheckAssembly"
8419: CheckAssembly(doc, 2, 1, 0)
            Case "A10a"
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
8439: stepName = "helpers.ApplyAppearance"
8440: ApplyAppearance(doc, occurrence2, "blue", "occurrence")
8441: stepName = "helpers.CheckAssembly"
8442: CheckAssembly(doc, 2, 1, 0)
            Case "A10b"
8444: stepName = "helpers.Dependency"
8445: filename1 = Dependency("P01a")
8446: stepName = "doc.Occurrences.AddByFilename"
8447: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8448: stepName = "helpers.ClearInitialRelations"
8449: ClearInitialRelations(occurrence2)
8450: stepName = "occurrence2.PutTransform"
8451: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8452: stepName = "doc.Relations3d.AddGround"
8453: ground3 = doc.Relations3d.AddGround(occurrence2)
8454: stepName = "helpers.Dependency"
8455: filename4 = Dependency("P02a")
8456: stepName = "doc.Occurrences.AddByFilename"
8457: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8458: stepName = "helpers.ClearInitialRelations"
8459: ClearInitialRelations(occurrence5)
8460: stepName = "occurrence5.PutTransform"
8461: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
8462: stepName = "helpers.ApplyAppearance"
8463: ApplyAppearance(doc, occurrence2, "green", "occurrence")
8464: stepName = "helpers.CheckAssembly"
8465: CheckAssembly(doc, 2, 1, 0)
            Case "A11a"
8467: stepName = "helpers.Dependency"
8468: filename1 = Dependency("P01a")
8469: stepName = "doc.Occurrences.AddByFilename"
8470: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8471: stepName = "helpers.ClearInitialRelations"
8472: ClearInitialRelations(occurrence2)
8473: stepName = "occurrence2.PutTransform"
8474: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8475: stepName = "doc.Relations3d.AddGround"
8476: ground3 = doc.Relations3d.AddGround(occurrence2)
8477: stepName = "helpers.Dependency"
8478: filename4 = Dependency("P01a")
8479: stepName = "doc.Occurrences.AddByFilename"
8480: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8481: stepName = "helpers.ClearInitialRelations"
8482: ClearInitialRelations(occurrence5)
8483: stepName = "occurrence5.PutTransform"
8484: occurrence5.PutTransform(0.04, 0.0, 0.0, 0, 0, 1.5707963267948966)
8485: stepName = "helpers.CheckFree"
8486: CheckFree(occurrence5, "block2", "XYZ", "XYZ")
8487: stepName = "helpers.CheckPlacements"
8488: array133 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8489: CheckPlacements(doc, array133)
8490: stepName = "helpers.CheckAssembly"
8491: CheckAssembly(doc, 2, 1, 0)
            Case "A11b"
8493: stepName = "helpers.Dependency"
8494: filename1 = Dependency("P01a")
8495: stepName = "doc.Occurrences.AddByFilename"
8496: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8497: stepName = "helpers.ClearInitialRelations"
8498: ClearInitialRelations(occurrence2)
8499: stepName = "occurrence2.PutTransform"
8500: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8501: stepName = "doc.Relations3d.AddGround"
8502: ground3 = doc.Relations3d.AddGround(occurrence2)
8503: stepName = "helpers.Dependency"
8504: filename4 = Dependency("P01a")
8505: stepName = "doc.Occurrences.AddByFilename"
8506: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8507: stepName = "helpers.ClearInitialRelations"
8508: ClearInitialRelations(occurrence5)
8509: stepName = "occurrence5.PutTransform"
8510: occurrence5.PutTransform(0.04, 0.0, 0.02, 3.141592653589793, 0, 0)
8511: stepName = "helpers.CheckFree"
8512: CheckFree(occurrence5, "block2", "XYZ", "XYZ")
8513: stepName = "helpers.CheckPlacements"
8514: array134 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 20.0, 1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, -1.0, 1.0, 1.0})
8515: CheckPlacements(doc, array134)
8516: stepName = "helpers.CheckAssembly"
8517: CheckAssembly(doc, 2, 1, 0)
            Case "A11c"
8519: stepName = "helpers.Dependency"
8520: filename1 = Dependency("P01a")
8521: stepName = "doc.Occurrences.AddByFilename"
8522: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8523: stepName = "helpers.ClearInitialRelations"
8524: ClearInitialRelations(occurrence2)
8525: stepName = "occurrence2.PutTransform"
8526: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8527: stepName = "doc.Relations3d.AddGround"
8528: ground3 = doc.Relations3d.AddGround(occurrence2)
8529: stepName = "helpers.Dependency"
8530: filename4 = Dependency("P01a")
8531: stepName = "doc.Occurrences.AddByFilename"
8532: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8533: stepName = "helpers.ClearInitialRelations"
8534: ClearInitialRelations(occurrence5)
8535: stepName = "occurrence5.PutTransform"
8536: occurrence5.PutTransform(0.04, 0.0, 0.0, 0, 1.5707963267948966, 0)
8537: stepName = "helpers.CheckFree"
8538: CheckFree(occurrence5, "block2", "XYZ", "XYZ")
8539: stepName = "helpers.CheckPlacements"
8540: array135 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 1.0, 0.0, -1.0, 0.0, 0.0, 1.0, 1.0})
8541: CheckPlacements(doc, array135)
8542: stepName = "helpers.CheckAssembly"
8543: CheckAssembly(doc, 2, 1, 0)
            Case "A12a"
8545: stepName = "helpers.SubAssemblyFile"
8546: filename1 = SubAssemblyFile(doc, "A12a/A12-sub", "A12-sub")
8547: stepName = "helpers.Dependency"
8548: filename2 = Dependency("P02a")
8549: stepName = "doc.Occurrences.AddByFilename"
8550: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8551: stepName = "helpers.ClearInitialRelations"
8552: ClearInitialRelations(occurrence3)
8553: stepName = "occurrence3.PutTransform"
8554: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8555: stepName = "doc.Relations3d.AddGround"
8556: ground4 = doc.Relations3d.AddGround(occurrence3)
8557: stepName = "doc.Occurrences.AddByFilename"
8558: occurrence5 = doc.Occurrences.AddByFilename(filename1)
8559: stepName = "helpers.ClearInitialRelations"
8560: ClearInitialRelations(occurrence5)
8561: stepName = "occurrence5.PutTransform"
8562: occurrence5.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
8563: stepName = "helpers.CheckFree"
8564: CheckFree(occurrence5, "sub", "XYZ", "XYZ")
8565: stepName = "helpers.CheckPlacements"
8566: array136 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 60.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8567: CheckPlacements(doc, array136)
8568: stepName = "helpers.CheckAssembly"
8569: CheckAssembly(doc, 2, 1, 0)
            Case "A12b"
8571: stepName = "helpers.SubAssemblyFile"
8572: filename1 = SubAssemblyFile(doc, "A12b/A12-sub", "A12-sub")
8573: stepName = "helpers.Dependency"
8574: filename2 = Dependency("P02a")
8575: stepName = "doc.Occurrences.AddByFilename"
8576: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8577: stepName = "helpers.ClearInitialRelations"
8578: ClearInitialRelations(occurrence3)
8579: stepName = "occurrence3.PutTransform"
8580: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8581: stepName = "doc.Relations3d.AddGround"
8582: ground4 = doc.Relations3d.AddGround(occurrence3)
8583: stepName = "doc.Occurrences.AddByFilename"
8584: occurrence5 = doc.Occurrences.AddByFilename(filename1)
8585: stepName = "helpers.ClearInitialRelations"
8586: ClearInitialRelations(occurrence5)
8587: stepName = "occurrence5.PutTransform"
8588: occurrence5.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
8589: stepName = "doc.Relations3d.AddGround"
8590: ground6 = doc.Relations3d.AddGround(occurrence5)
8591: stepName = "helpers.CheckPlacements"
8592: array137 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 60.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8593: CheckPlacements(doc, array137)
8594: stepName = "helpers.CheckAssembly"
8595: CheckAssembly(doc, 2, 2, 0)
            Case "A12c"
8597: stepName = "helpers.SubAssemblyFile"
8598: filename1 = SubAssemblyFile(doc, "A12c/A12-sub", "A12-sub")
8599: stepName = "helpers.Dependency"
8600: filename2 = Dependency("P02a")
8601: stepName = "doc.Occurrences.AddByFilename"
8602: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8603: stepName = "helpers.ClearInitialRelations"
8604: ClearInitialRelations(occurrence3)
8605: stepName = "occurrence3.PutTransform"
8606: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8607: stepName = "doc.Relations3d.AddGround"
8608: ground4 = doc.Relations3d.AddGround(occurrence3)
8609: stepName = "doc.Occurrences.AddByFilename"
8610: occurrence5 = doc.Occurrences.AddByFilename(filename1)
8611: stepName = "helpers.ClearInitialRelations"
8612: ClearInitialRelations(occurrence5)
8613: stepName = "occurrence5.PutTransform"
8614: occurrence5.PutTransform(0.06, 0.0, 0.0, 0, 0, 1.5707963267948966)
8615: stepName = "helpers.CheckFree"
8616: CheckFree(occurrence5, "sub", "XYZ", "XYZ")
8617: stepName = "helpers.CheckPlacements"
8618: array138 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 60.0, 0.0, 10.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8619: CheckPlacements(doc, array138)
8620: stepName = "helpers.CheckAssembly"
8621: CheckAssembly(doc, 2, 1, 0)
            Case "A13a"
8623: stepName = "helpers.SubAssemblyFile"
8624: filename1 = SubAssemblyFile(doc, "A13a/A13-pair", "A13-pair")
8625: stepName = "helpers.SubAssemblyFile"
8626: filename2 = SubAssemblyFile(doc, "A13a/A13-mid", "A13-mid")
8627: stepName = "doc.Occurrences.AddByFilename"
8628: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8629: stepName = "helpers.ClearInitialRelations"
8630: ClearInitialRelations(occurrence3)
8631: stepName = "occurrence3.PutTransform"
8632: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8633: stepName = "doc.Relations3d.AddGround"
8634: ground4 = doc.Relations3d.AddGround(occurrence3)
8635: stepName = "helpers.CheckPlacements"
8636: array139 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8637: CheckPlacements(doc, array139)
8638: stepName = "helpers.CheckAssembly"
8639: CheckAssembly(doc, 1, 1, 0)
            Case "A13b"
8641: stepName = "helpers.SubAssemblyFile"
8642: filename1 = SubAssemblyFile(doc, "A13b/A13-pair", "A13-pair")
8643: stepName = "helpers.SubAssemblyFile"
8644: filename2 = SubAssemblyFile(doc, "A13b/A13-mid", "A13-mid")
8645: stepName = "doc.Occurrences.AddByFilename"
8646: occurrence3 = doc.Occurrences.AddByFilename(filename2)
8647: stepName = "helpers.ClearInitialRelations"
8648: ClearInitialRelations(occurrence3)
8649: stepName = "occurrence3.PutTransform"
8650: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8651: stepName = "doc.Relations3d.AddGround"
8652: ground4 = doc.Relations3d.AddGround(occurrence3)
8653: stepName = "doc.Occurrences.AddByFilename"
8654: occurrence5 = doc.Occurrences.AddByFilename(filename2)
8655: stepName = "helpers.ClearInitialRelations"
8656: ClearInitialRelations(occurrence5)
8657: stepName = "occurrence5.PutTransform"
8658: occurrence5.PutTransform(0.08, 0.0, 0.0, 0, 0, 1.5707963267948966)
8659: stepName = "helpers.CheckFree"
8660: CheckFree(occurrence5, "mid2", "XYZ", "XYZ")
8661: stepName = "helpers.CheckPlacements"
8662: array140 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 80.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 80.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 80.0, 0.0, 10.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
8663: CheckPlacements(doc, array140)
8664: stepName = "helpers.CheckAssembly"
8665: CheckAssembly(doc, 2, 1, 0)
            Case "A14a"
8667: stepName = "helpers.Dependency"
8668: filename1 = Dependency("P01a")
8669: stepName = "doc.Occurrences.AddByFilename"
8670: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8671: stepName = "helpers.ClearInitialRelations"
8672: ClearInitialRelations(occurrence2)
8673: stepName = "occurrence2.PutTransform"
8674: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8675: stepName = "doc.Relations3d.AddGround"
8676: ground3 = doc.Relations3d.AddGround(occurrence2)
8677: stepName = "helpers.Dependency"
8678: filename4 = Dependency("P01a")
8679: stepName = "doc.Occurrences.AddByFilename"
8680: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8681: stepName = "helpers.ClearInitialRelations"
8682: ClearInitialRelations(occurrence5)
8683: stepName = "occurrence5.PutTransform"
8684: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
8685: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8686: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8687: stepName = "helpers.FaceAt"
8688: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
8689: stepName = "doc.CreateReference"
8690: reference8 = doc.CreateReference(occurrence5, face7)
8691: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8692: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8693: stepName = "helpers.FaceAt"
8694: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8695: stepName = "doc.CreateReference"
8696: reference11 = doc.CreateReference(occurrence2, face10)
8697: stepName = "doc.Relations3d.AddPlanar"
8698: array141 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
8699: array142 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8700: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array141, array142)
8701: stepName = "relation12.FixedOffset"
8702: relation12.FixedOffset = True
8703: stepName = "relation12.Offset"
8704: relation12.Offset = 0.0
8705: stepName = "relation12.NormalsAligned"
8706: relation12.NormalsAligned = False
8707: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8708: componentmodel13 = occurrence5.OccurrenceDocument.Models.Item(1)
8709: stepName = "helpers.FaceAt"
8710: face14 = FaceAt(componentmodel13, 0.01, 0.0, 0.005, 1, 0, 0)
8711: stepName = "doc.CreateReference"
8712: reference15 = doc.CreateReference(occurrence5, face14)
8713: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8714: componentmodel16 = occurrence2.OccurrenceDocument.Models.Item(1)
8715: stepName = "helpers.FaceAt"
8716: face17 = FaceAt(componentmodel16, 0.01, 0.0, 0.005, 1, 0, 0)
8717: stepName = "doc.CreateReference"
8718: reference18 = doc.CreateReference(occurrence2, face17)
8719: stepName = "doc.Relations3d.AddPlanar"
8720: array143 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
8721: array144 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
8722: relation19 = doc.Relations3d.AddPlanar(reference15, reference18, True, array143, array144)
8723: stepName = "relation19.FixedOffset"
8724: relation19.FixedOffset = True
8725: stepName = "relation19.Offset"
8726: relation19.Offset = 0.0
8727: stepName = "relation19.NormalsAligned"
8728: relation19.NormalsAligned = True
8729: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8730: componentmodel20 = occurrence5.OccurrenceDocument.Models.Item(1)
8731: stepName = "helpers.FaceAt"
8732: face21 = FaceAt(componentmodel20, 0.0, 0.015, 0.005, 0, 1, 0)
8733: stepName = "doc.CreateReference"
8734: reference22 = doc.CreateReference(occurrence5, face21)
8735: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8736: componentmodel23 = occurrence2.OccurrenceDocument.Models.Item(1)
8737: stepName = "helpers.FaceAt"
8738: face24 = FaceAt(componentmodel23, 0.0, 0.015, 0.005, 0, 1, 0)
8739: stepName = "doc.CreateReference"
8740: reference25 = doc.CreateReference(occurrence2, face24)
8741: stepName = "doc.Relations3d.AddPlanar"
8742: array145 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
8743: array146 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
8744: relation26 = doc.Relations3d.AddPlanar(reference22, reference25, True, array145, array146)
8745: stepName = "relation26.FixedOffset"
8746: relation26.FixedOffset = True
8747: stepName = "relation26.Offset"
8748: relation26.Offset = 0.0
8749: stepName = "relation26.NormalsAligned"
8750: relation26.NormalsAligned = True
8751: stepName = "helpers.CheckJoint"
8752: CheckJoint(relation12, "planar", 0.0, 0.0, False)
8753: stepName = "helpers.CheckJoint"
8754: CheckJoint(relation19, "planar", 0.0, 0.0, True)
8755: stepName = "helpers.CheckJoint"
8756: CheckJoint(relation26, "planar", 0.0, 0.0, True)
8757: stepName = "helpers.CheckFree"
8758: CheckFree(occurrence5, "block2", "", "")
8759: stepName = "helpers.CheckPlacements"
8760: array147 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8761: CheckPlacements(doc, array147)
8762: stepName = "helpers.CheckAssembly"
8763: CheckAssembly(doc, 2, 4, 3)
            Case "A14b"
8765: stepName = "helpers.Dependency"
8766: filename1 = Dependency("P01a")
8767: stepName = "doc.Occurrences.AddByFilename"
8768: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8769: stepName = "helpers.ClearInitialRelations"
8770: ClearInitialRelations(occurrence2)
8771: stepName = "occurrence2.PutTransform"
8772: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8773: stepName = "doc.Relations3d.AddGround"
8774: ground3 = doc.Relations3d.AddGround(occurrence2)
8775: stepName = "helpers.Dependency"
8776: filename4 = Dependency("P01a")
8777: stepName = "doc.Occurrences.AddByFilename"
8778: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8779: stepName = "helpers.ClearInitialRelations"
8780: ClearInitialRelations(occurrence5)
8781: stepName = "occurrence5.PutTransform"
8782: occurrence5.PutTransform(0.005, 0.0, 0.01, 0, 0, 0)
8783: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8784: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8785: stepName = "helpers.FaceAt"
8786: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
8787: stepName = "doc.CreateReference"
8788: reference8 = doc.CreateReference(occurrence5, face7)
8789: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8790: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8791: stepName = "helpers.FaceAt"
8792: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8793: stepName = "doc.CreateReference"
8794: reference11 = doc.CreateReference(occurrence2, face10)
8795: stepName = "doc.Relations3d.AddPlanar"
8796: array148 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
8797: array149 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8798: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array148, array149)
8799: stepName = "relation12.FixedOffset"
8800: relation12.FixedOffset = True
8801: stepName = "relation12.Offset"
8802: relation12.Offset = 0.0
8803: stepName = "relation12.NormalsAligned"
8804: relation12.NormalsAligned = False
8805: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8806: componentmodel13 = occurrence5.OccurrenceDocument.Models.Item(1)
8807: stepName = "helpers.FaceAt"
8808: face14 = FaceAt(componentmodel13, 0.01, 0.0, 0.005, 1, 0, 0)
8809: stepName = "doc.CreateReference"
8810: reference15 = doc.CreateReference(occurrence5, face14)
8811: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8812: componentmodel16 = occurrence2.OccurrenceDocument.Models.Item(1)
8813: stepName = "helpers.FaceAt"
8814: face17 = FaceAt(componentmodel16, 0.01, 0.0, 0.005, 1, 0, 0)
8815: stepName = "doc.CreateReference"
8816: reference18 = doc.CreateReference(occurrence2, face17)
8817: stepName = "doc.Relations3d.AddPlanar"
8818: array150 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
8819: array151 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
8820: relation19 = doc.Relations3d.AddPlanar(reference15, reference18, True, array150, array151)
8821: stepName = "relation19.FixedOffset"
8822: relation19.FixedOffset = True
8823: stepName = "relation19.Offset"
8824: relation19.Offset = -0.005
8825: stepName = "relation19.NormalsAligned"
8826: relation19.NormalsAligned = True
8827: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8828: componentmodel20 = occurrence5.OccurrenceDocument.Models.Item(1)
8829: stepName = "helpers.FaceAt"
8830: face21 = FaceAt(componentmodel20, 0.0, 0.015, 0.005, 0, 1, 0)
8831: stepName = "doc.CreateReference"
8832: reference22 = doc.CreateReference(occurrence5, face21)
8833: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8834: componentmodel23 = occurrence2.OccurrenceDocument.Models.Item(1)
8835: stepName = "helpers.FaceAt"
8836: face24 = FaceAt(componentmodel23, 0.0, 0.015, 0.005, 0, 1, 0)
8837: stepName = "doc.CreateReference"
8838: reference25 = doc.CreateReference(occurrence2, face24)
8839: stepName = "doc.Relations3d.AddPlanar"
8840: array152 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
8841: array153 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
8842: relation26 = doc.Relations3d.AddPlanar(reference22, reference25, True, array152, array153)
8843: stepName = "relation26.FixedOffset"
8844: relation26.FixedOffset = True
8845: stepName = "relation26.Offset"
8846: relation26.Offset = 0.0
8847: stepName = "relation26.NormalsAligned"
8848: relation26.NormalsAligned = True
8849: stepName = "helpers.CheckJoint"
8850: CheckJoint(relation12, "planar", 0.0, 0.0, False)
8851: stepName = "helpers.CheckJoint"
8852: CheckJoint(relation19, "planar", -0.005, 0.0, True)
8853: stepName = "helpers.CheckJoint"
8854: CheckJoint(relation26, "planar", 0.0, 0.0, True)
8855: stepName = "helpers.CheckFree"
8856: CheckFree(occurrence5, "block2", "", "")
8857: stepName = "helpers.CheckPlacements"
8858: array154 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 5.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8859: CheckPlacements(doc, array154)
8860: stepName = "helpers.CheckAssembly"
8861: CheckAssembly(doc, 2, 4, 3)
            Case "A14c"
8863: stepName = "helpers.Dependency"
8864: filename1 = Dependency("P01a")
8865: stepName = "doc.Occurrences.AddByFilename"
8866: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8867: stepName = "helpers.ClearInitialRelations"
8868: ClearInitialRelations(occurrence2)
8869: stepName = "occurrence2.PutTransform"
8870: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8871: stepName = "doc.Relations3d.AddGround"
8872: ground3 = doc.Relations3d.AddGround(occurrence2)
8873: stepName = "helpers.Dependency"
8874: filename4 = Dependency("P01a")
8875: stepName = "doc.Occurrences.AddByFilename"
8876: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8877: stepName = "helpers.ClearInitialRelations"
8878: ClearInitialRelations(occurrence5)
8879: stepName = "occurrence5.PutTransform"
8880: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 3.141592653589793)
8881: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8882: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
8883: stepName = "helpers.FaceAt"
8884: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
8885: stepName = "doc.CreateReference"
8886: reference8 = doc.CreateReference(occurrence5, face7)
8887: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8888: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
8889: stepName = "helpers.FaceAt"
8890: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
8891: stepName = "doc.CreateReference"
8892: reference11 = doc.CreateReference(occurrence2, face10)
8893: stepName = "doc.Relations3d.AddPlanar"
8894: array155 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
8895: array156 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
8896: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array155, array156)
8897: stepName = "relation12.FixedOffset"
8898: relation12.FixedOffset = True
8899: stepName = "relation12.Offset"
8900: relation12.Offset = 0.0
8901: stepName = "relation12.NormalsAligned"
8902: relation12.NormalsAligned = False
8903: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8904: componentmodel13 = occurrence5.OccurrenceDocument.Models.Item(1)
8905: stepName = "helpers.FaceAt"
8906: face14 = FaceAt(componentmodel13, -0.01, 0.0, 0.005, -1, 0, 0)
8907: stepName = "doc.CreateReference"
8908: reference15 = doc.CreateReference(occurrence5, face14)
8909: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8910: componentmodel16 = occurrence2.OccurrenceDocument.Models.Item(1)
8911: stepName = "helpers.FaceAt"
8912: face17 = FaceAt(componentmodel16, 0.01, 0.0, 0.005, 1, 0, 0)
8913: stepName = "doc.CreateReference"
8914: reference18 = doc.CreateReference(occurrence2, face17)
8915: stepName = "doc.Relations3d.AddPlanar"
8916: array157 = TypedArray("Double", New Object() {-0.01, 0.0, 0.005})
8917: array158 = TypedArray("Double", New Object() {0.01, 0.0, 0.005})
8918: relation19 = doc.Relations3d.AddPlanar(reference15, reference18, True, array157, array158)
8919: stepName = "relation19.FixedOffset"
8920: relation19.FixedOffset = True
8921: stepName = "relation19.Offset"
8922: relation19.Offset = 0.0
8923: stepName = "relation19.NormalsAligned"
8924: relation19.NormalsAligned = True
8925: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8926: componentmodel20 = occurrence5.OccurrenceDocument.Models.Item(1)
8927: stepName = "helpers.FaceAt"
8928: face21 = FaceAt(componentmodel20, 0.0, -0.015, 0.005, 0, -1, 0)
8929: stepName = "doc.CreateReference"
8930: reference22 = doc.CreateReference(occurrence5, face21)
8931: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8932: componentmodel23 = occurrence2.OccurrenceDocument.Models.Item(1)
8933: stepName = "helpers.FaceAt"
8934: face24 = FaceAt(componentmodel23, 0.0, 0.015, 0.005, 0, 1, 0)
8935: stepName = "doc.CreateReference"
8936: reference25 = doc.CreateReference(occurrence2, face24)
8937: stepName = "doc.Relations3d.AddPlanar"
8938: array159 = TypedArray("Double", New Object() {0.0, -0.015, 0.005})
8939: array160 = TypedArray("Double", New Object() {0.0, 0.015, 0.005})
8940: relation26 = doc.Relations3d.AddPlanar(reference22, reference25, True, array159, array160)
8941: stepName = "relation26.FixedOffset"
8942: relation26.FixedOffset = True
8943: stepName = "relation26.Offset"
8944: relation26.Offset = 0.0
8945: stepName = "relation26.NormalsAligned"
8946: relation26.NormalsAligned = True
8947: stepName = "helpers.CheckJoint"
8948: CheckJoint(relation12, "planar", 0.0, 0.0, False)
8949: stepName = "helpers.CheckJoint"
8950: CheckJoint(relation19, "planar", 0.0, 0.0, True)
8951: stepName = "helpers.CheckJoint"
8952: CheckJoint(relation26, "planar", 0.0, 0.0, True)
8953: stepName = "helpers.CheckFree"
8954: CheckFree(occurrence5, "block2", "", "")
8955: stepName = "helpers.CheckPlacements"
8956: array161 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, -1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
8957: CheckPlacements(doc, array161)
8958: stepName = "helpers.CheckAssembly"
8959: CheckAssembly(doc, 2, 4, 3)
            Case "A15a"
8961: stepName = "helpers.Dependency"
8962: filename1 = Dependency("P02a")
8963: stepName = "doc.Occurrences.AddByFilename"
8964: occurrence2 = doc.Occurrences.AddByFilename(filename1)
8965: stepName = "helpers.ClearInitialRelations"
8966: ClearInitialRelations(occurrence2)
8967: stepName = "occurrence2.PutTransform"
8968: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8969: stepName = "doc.Relations3d.AddGround"
8970: ground3 = doc.Relations3d.AddGround(occurrence2)
8971: stepName = "helpers.Dependency"
8972: filename4 = Dependency("P01a")
8973: stepName = "doc.Occurrences.AddByFilename"
8974: occurrence5 = doc.Occurrences.AddByFilename(filename4)
8975: stepName = "helpers.ClearInitialRelations"
8976: ClearInitialRelations(occurrence5)
8977: stepName = "occurrence5.PutTransform"
8978: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
8979: stepName = "helpers.AxialZ"
8980: axial6 = AxialZ(doc, occurrence5, occurrence2, True)
8981: stepName = "occurrence5.OccurrenceDocument.Models.Item"
8982: componentmodel7 = occurrence5.OccurrenceDocument.Models.Item(1)
8983: stepName = "helpers.FaceAt"
8984: face8 = FaceAt(componentmodel7, 0.0, 0.0, 0.0, 0, 0, -1)
8985: stepName = "doc.CreateReference"
8986: reference9 = doc.CreateReference(occurrence5, face8)
8987: stepName = "occurrence2.OccurrenceDocument.Models.Item"
8988: componentmodel10 = occurrence2.OccurrenceDocument.Models.Item(1)
8989: stepName = "helpers.FaceAt"
8990: face11 = FaceAt(componentmodel10, 0.025, 0.0, 0.0, 0, 0, -1)
8991: stepName = "doc.CreateReference"
8992: reference12 = doc.CreateReference(occurrence2, face11)
8993: stepName = "doc.Relations3d.AddPlanar"
8994: array162 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
8995: array163 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
8996: relation13 = doc.Relations3d.AddPlanar(reference9, reference12, True, array162, array163)
8997: stepName = "relation13.FixedOffset"
8998: relation13.FixedOffset = True
8999: stepName = "relation13.Offset"
9000: relation13.Offset = 0.0
9001: stepName = "relation13.NormalsAligned"
9002: relation13.NormalsAligned = True
9003: stepName = "helpers.CardNote"
9004: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9005: stepName = "occurrence5.PutTransform"
9006: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9007: stepName = "helpers.CheckJoint"
9008: CheckJoint(axial6, "axialz", 0.0, 0.0, True)
9009: stepName = "helpers.CheckJoint"
9010: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9011: stepName = "helpers.CheckFree"
9012: CheckFree(occurrence5, "block", "Z", "")
9013: stepName = "helpers.CheckPlacements"
9014: array164 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9015: CheckPlacements(doc, array164)
9016: stepName = "helpers.CheckAssembly"
9017: CheckAssembly(doc, 2, 3, 2)
            Case "A15b"
9019: stepName = "helpers.Dependency"
9020: filename1 = Dependency("P02a")
9021: stepName = "doc.Occurrences.AddByFilename"
9022: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9023: stepName = "helpers.ClearInitialRelations"
9024: ClearInitialRelations(occurrence2)
9025: stepName = "occurrence2.PutTransform"
9026: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9027: stepName = "doc.Relations3d.AddGround"
9028: ground3 = doc.Relations3d.AddGround(occurrence2)
9029: stepName = "helpers.Dependency"
9030: filename4 = Dependency("P01a")
9031: stepName = "doc.Occurrences.AddByFilename"
9032: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9033: stepName = "helpers.ClearInitialRelations"
9034: ClearInitialRelations(occurrence5)
9035: stepName = "occurrence5.PutTransform"
9036: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0.5235987755982988)
9037: stepName = "helpers.AxialZ"
9038: axial6 = AxialZ(doc, occurrence5, occurrence2, True)
9039: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9040: componentmodel7 = occurrence5.OccurrenceDocument.Models.Item(1)
9041: stepName = "helpers.FaceAt"
9042: face8 = FaceAt(componentmodel7, 0.0, 0.0, 0.0, 0, 0, -1)
9043: stepName = "doc.CreateReference"
9044: reference9 = doc.CreateReference(occurrence5, face8)
9045: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9046: componentmodel10 = occurrence2.OccurrenceDocument.Models.Item(1)
9047: stepName = "helpers.FaceAt"
9048: face11 = FaceAt(componentmodel10, 0.025, 0.0, 0.0, 0, 0, -1)
9049: stepName = "doc.CreateReference"
9050: reference12 = doc.CreateReference(occurrence2, face11)
9051: stepName = "doc.Relations3d.AddPlanar"
9052: array165 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9053: array166 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
9054: relation13 = doc.Relations3d.AddPlanar(reference9, reference12, True, array165, array166)
9055: stepName = "relation13.FixedOffset"
9056: relation13.FixedOffset = True
9057: stepName = "relation13.Offset"
9058: relation13.Offset = 0.0
9059: stepName = "relation13.NormalsAligned"
9060: relation13.NormalsAligned = True
9061: stepName = "helpers.CardNote"
9062: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9063: stepName = "occurrence5.PutTransform"
9064: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0.5235987755982988)
9065: stepName = "helpers.CheckJoint"
9066: CheckJoint(axial6, "axialz", 0.0, 0.0, True)
9067: stepName = "helpers.CheckJoint"
9068: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9069: stepName = "helpers.CheckFree"
9070: CheckFree(occurrence5, "block", "Z", "")
9071: stepName = "helpers.CheckPlacements"
9072: array167 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 0.866025, -0.5, 0.0, 0.5, 0.866025, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9073: CheckPlacements(doc, array167)
9074: stepName = "helpers.CheckAssembly"
9075: CheckAssembly(doc, 2, 3, 2)
            Case "A15c"
9077: stepName = "helpers.Dependency"
9078: filename1 = Dependency("P02a")
9079: stepName = "doc.Occurrences.AddByFilename"
9080: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9081: stepName = "helpers.ClearInitialRelations"
9082: ClearInitialRelations(occurrence2)
9083: stepName = "occurrence2.PutTransform"
9084: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9085: stepName = "doc.Relations3d.AddGround"
9086: ground3 = doc.Relations3d.AddGround(occurrence2)
9087: stepName = "helpers.Dependency"
9088: filename4 = Dependency("P01a")
9089: stepName = "doc.Occurrences.AddByFilename"
9090: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9091: stepName = "helpers.ClearInitialRelations"
9092: ClearInitialRelations(occurrence5)
9093: stepName = "occurrence5.PutTransform"
9094: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 1.5707963267948966)
9095: stepName = "helpers.AxialZ"
9096: axial6 = AxialZ(doc, occurrence5, occurrence2, True)
9097: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9098: componentmodel7 = occurrence5.OccurrenceDocument.Models.Item(1)
9099: stepName = "helpers.FaceAt"
9100: face8 = FaceAt(componentmodel7, 0.0, 0.0, 0.0, 0, 0, -1)
9101: stepName = "doc.CreateReference"
9102: reference9 = doc.CreateReference(occurrence5, face8)
9103: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9104: componentmodel10 = occurrence2.OccurrenceDocument.Models.Item(1)
9105: stepName = "helpers.FaceAt"
9106: face11 = FaceAt(componentmodel10, 0.025, 0.0, 0.0, 0, 0, -1)
9107: stepName = "doc.CreateReference"
9108: reference12 = doc.CreateReference(occurrence2, face11)
9109: stepName = "doc.Relations3d.AddPlanar"
9110: array168 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9111: array169 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
9112: relation13 = doc.Relations3d.AddPlanar(reference9, reference12, True, array168, array169)
9113: stepName = "relation13.FixedOffset"
9114: relation13.FixedOffset = True
9115: stepName = "relation13.Offset"
9116: relation13.Offset = 0.0
9117: stepName = "relation13.NormalsAligned"
9118: relation13.NormalsAligned = True
9119: stepName = "helpers.CardNote"
9120: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9121: stepName = "occurrence5.PutTransform"
9122: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 1.5707963267948966)
9123: stepName = "helpers.CheckJoint"
9124: CheckJoint(axial6, "axialz", 0.0, 0.0, True)
9125: stepName = "helpers.CheckJoint"
9126: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9127: stepName = "helpers.CheckFree"
9128: CheckFree(occurrence5, "block", "Z", "")
9129: stepName = "helpers.CheckPlacements"
9130: array170 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9131: CheckPlacements(doc, array170)
9132: stepName = "helpers.CheckAssembly"
9133: CheckAssembly(doc, 2, 3, 2)
            Case "A16a"
9135: stepName = "helpers.Dependency"
9136: filename1 = Dependency("P01a")
9137: stepName = "doc.Occurrences.AddByFilename"
9138: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9139: stepName = "helpers.ClearInitialRelations"
9140: ClearInitialRelations(occurrence2)
9141: stepName = "occurrence2.PutTransform"
9142: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9143: stepName = "doc.Relations3d.AddGround"
9144: ground3 = doc.Relations3d.AddGround(occurrence2)
9145: stepName = "helpers.Dependency"
9146: filename4 = Dependency("P01a")
9147: stepName = "doc.Occurrences.AddByFilename"
9148: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9149: stepName = "helpers.ClearInitialRelations"
9150: ClearInitialRelations(occurrence5)
9151: stepName = "occurrence5.PutTransform"
9152: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
9153: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9154: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9155: stepName = "helpers.FaceAt"
9156: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9157: stepName = "doc.CreateReference"
9158: reference8 = doc.CreateReference(occurrence5, face7)
9159: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9160: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9161: stepName = "helpers.FaceAt"
9162: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9163: stepName = "doc.CreateReference"
9164: reference11 = doc.CreateReference(occurrence2, face10)
9165: stepName = "doc.Relations3d.AddPlanar"
9166: array171 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9167: array172 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9168: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array171, array172)
9169: stepName = "relation12.FixedOffset"
9170: relation12.FixedOffset = True
9171: stepName = "relation12.Offset"
9172: relation12.Offset = 0.0
9173: stepName = "relation12.NormalsAligned"
9174: relation12.NormalsAligned = False
9175: stepName = "helpers.PlaneAlign"
9176: relation13 = PlaneAlign(doc, occurrence5, "XZ", occurrence2, "XZ", True, 0.0, 0.0, 0.0, False)
9177: stepName = "helpers.PlaneAlign"
9178: relation14 = PlaneAlign(doc, occurrence5, "YZ", occurrence2, "YZ", True, 0.0, -0.02, 0.02, True)
9179: stepName = "occurrence5.PutTransform"
9180: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
9181: stepName = "helpers.CheckJoint"
9182: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9183: stepName = "helpers.CheckJoint"
9184: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9185: stepName = "helpers.CheckJoint"
9186: CheckJoint(relation14, "ranged", -0.02, 0.02, True)
9187: stepName = "helpers.CheckFree"
9188: CheckFree(occurrence5, "block2", "", "X")
9189: stepName = "helpers.CheckPlacements"
9190: array173 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9191: CheckPlacements(doc, array173)
9192: stepName = "helpers.CheckAssembly"
9193: CheckAssembly(doc, 2, 4, 3)
            Case "A16b"
9195: stepName = "helpers.Dependency"
9196: filename1 = Dependency("P01a")
9197: stepName = "doc.Occurrences.AddByFilename"
9198: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9199: stepName = "helpers.ClearInitialRelations"
9200: ClearInitialRelations(occurrence2)
9201: stepName = "occurrence2.PutTransform"
9202: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9203: stepName = "doc.Relations3d.AddGround"
9204: ground3 = doc.Relations3d.AddGround(occurrence2)
9205: stepName = "helpers.Dependency"
9206: filename4 = Dependency("P01a")
9207: stepName = "doc.Occurrences.AddByFilename"
9208: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9209: stepName = "helpers.ClearInitialRelations"
9210: ClearInitialRelations(occurrence5)
9211: stepName = "occurrence5.PutTransform"
9212: occurrence5.PutTransform(0.02, 0.0, 0.01, 0, 0, 0)
9213: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9214: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9215: stepName = "helpers.FaceAt"
9216: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9217: stepName = "doc.CreateReference"
9218: reference8 = doc.CreateReference(occurrence5, face7)
9219: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9220: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9221: stepName = "helpers.FaceAt"
9222: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9223: stepName = "doc.CreateReference"
9224: reference11 = doc.CreateReference(occurrence2, face10)
9225: stepName = "doc.Relations3d.AddPlanar"
9226: array174 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9227: array175 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9228: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array174, array175)
9229: stepName = "relation12.FixedOffset"
9230: relation12.FixedOffset = True
9231: stepName = "relation12.Offset"
9232: relation12.Offset = 0.0
9233: stepName = "relation12.NormalsAligned"
9234: relation12.NormalsAligned = False
9235: stepName = "helpers.PlaneAlign"
9236: relation13 = PlaneAlign(doc, occurrence5, "XZ", occurrence2, "XZ", True, 0.0, 0.0, 0.0, False)
9237: stepName = "helpers.PlaneAlign"
9238: relation14 = PlaneAlign(doc, occurrence5, "YZ", occurrence2, "YZ", True, 0.02, -0.02, 0.02, True)
9239: stepName = "occurrence5.PutTransform"
9240: occurrence5.PutTransform(0.02, 0.0, 0.01, 0, 0, 0)
9241: stepName = "helpers.CheckJoint"
9242: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9243: stepName = "helpers.CheckJoint"
9244: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9245: stepName = "helpers.CheckJoint"
9246: CheckJoint(relation14, "ranged", -0.02, 0.02, True)
9247: stepName = "helpers.CheckFree"
9248: CheckFree(occurrence5, "block2", "", "X")
9249: stepName = "helpers.CheckPlacements"
9250: array176 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 20.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9251: CheckPlacements(doc, array176)
9252: stepName = "helpers.CheckAssembly"
9253: CheckAssembly(doc, 2, 4, 3)
            Case "A16c"
9255: stepName = "helpers.Dependency"
9256: filename1 = Dependency("P01a")
9257: stepName = "doc.Occurrences.AddByFilename"
9258: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9259: stepName = "helpers.ClearInitialRelations"
9260: ClearInitialRelations(occurrence2)
9261: stepName = "occurrence2.PutTransform"
9262: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9263: stepName = "doc.Relations3d.AddGround"
9264: ground3 = doc.Relations3d.AddGround(occurrence2)
9265: stepName = "helpers.Dependency"
9266: filename4 = Dependency("P01a")
9267: stepName = "doc.Occurrences.AddByFilename"
9268: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9269: stepName = "helpers.ClearInitialRelations"
9270: ClearInitialRelations(occurrence5)
9271: stepName = "occurrence5.PutTransform"
9272: occurrence5.PutTransform(0.04, 0.0, 0.01, 0, 0, 0)
9273: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9274: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9275: stepName = "helpers.FaceAt"
9276: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9277: stepName = "doc.CreateReference"
9278: reference8 = doc.CreateReference(occurrence5, face7)
9279: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9280: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9281: stepName = "helpers.FaceAt"
9282: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9283: stepName = "doc.CreateReference"
9284: reference11 = doc.CreateReference(occurrence2, face10)
9285: stepName = "doc.Relations3d.AddPlanar"
9286: array177 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9287: array178 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9288: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array177, array178)
9289: stepName = "relation12.FixedOffset"
9290: relation12.FixedOffset = True
9291: stepName = "relation12.Offset"
9292: relation12.Offset = 0.0
9293: stepName = "relation12.NormalsAligned"
9294: relation12.NormalsAligned = False
9295: stepName = "helpers.PlaneAlign"
9296: relation13 = PlaneAlign(doc, occurrence5, "XZ", occurrence2, "XZ", True, 0.0, 0.0, 0.0, False)
9297: stepName = "helpers.PlaneAlign"
9298: relation14 = PlaneAlign(doc, occurrence5, "YZ", occurrence2, "YZ", True, 0.04, -0.04, 0.0, True)
9299: stepName = "occurrence5.PutTransform"
9300: occurrence5.PutTransform(0.04, 0.0, 0.01, 0, 0, 0)
9301: stepName = "helpers.CheckJoint"
9302: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9303: stepName = "helpers.CheckJoint"
9304: CheckJoint(relation13, "planar", 0.0, 0.0, True)
9305: stepName = "helpers.CheckJoint"
9306: CheckJoint(relation14, "ranged", -0.04, 0.0, True)
9307: stepName = "helpers.CheckFree"
9308: CheckFree(occurrence5, "block2", "", "X")
9309: stepName = "helpers.CheckPlacements"
9310: array179 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9311: CheckPlacements(doc, array179)
9312: stepName = "helpers.CheckAssembly"
9313: CheckAssembly(doc, 2, 4, 3)
            Case "A17a"
9315: stepName = "helpers.Dependency"
9316: filename1 = Dependency("P02a")
9317: stepName = "doc.Occurrences.AddByFilename"
9318: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9319: stepName = "helpers.ClearInitialRelations"
9320: ClearInitialRelations(occurrence2)
9321: stepName = "occurrence2.PutTransform"
9322: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9323: stepName = "doc.Relations3d.AddGround"
9324: ground3 = doc.Relations3d.AddGround(occurrence2)
9325: stepName = "helpers.Dependency"
9326: filename4 = Dependency("P01a")
9327: stepName = "doc.Occurrences.AddByFilename"
9328: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9329: stepName = "helpers.ClearInitialRelations"
9330: ClearInitialRelations(occurrence5)
9331: stepName = "occurrence5.PutTransform"
9332: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9333: stepName = "helpers.AxialZ"
9334: axial6 = AxialZ(doc, occurrence5, occurrence2, True)
9335: stepName = "helpers.PlaneAlign"
9336: relation7 = PlaneAlign(doc, occurrence5, "XY", occurrence2, "XY", True, 0.0, -0.04, 0.0, True)
9337: stepName = "occurrence5.PutTransform"
9338: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9339: stepName = "helpers.CheckJoint"
9340: CheckJoint(axial6, "axialz", 0.0, 0.0, True)
9341: stepName = "helpers.CheckJoint"
9342: CheckJoint(relation7, "ranged", -0.04, 0.0, True)
9343: stepName = "helpers.CheckFree"
9344: CheckFree(occurrence5, "block", "Z", "Z")
9345: stepName = "helpers.CheckPlacements"
9346: array180 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9347: CheckPlacements(doc, array180)
9348: stepName = "helpers.CheckAssembly"
9349: CheckAssembly(doc, 2, 3, 2)
            Case "A17b"
9351: stepName = "helpers.Dependency"
9352: filename1 = Dependency("P02a")
9353: stepName = "doc.Occurrences.AddByFilename"
9354: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9355: stepName = "helpers.ClearInitialRelations"
9356: ClearInitialRelations(occurrence2)
9357: stepName = "occurrence2.PutTransform"
9358: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9359: stepName = "doc.Relations3d.AddGround"
9360: ground3 = doc.Relations3d.AddGround(occurrence2)
9361: stepName = "helpers.Dependency"
9362: filename4 = Dependency("P01a")
9363: stepName = "doc.Occurrences.AddByFilename"
9364: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9365: stepName = "helpers.ClearInitialRelations"
9366: ClearInitialRelations(occurrence5)
9367: stepName = "occurrence5.PutTransform"
9368: occurrence5.PutTransform(0.0, 0.0, 0.035, 0, 0, 0.7853981633974483)
9369: stepName = "helpers.AxialZ"
9370: axial6 = AxialZ(doc, occurrence5, occurrence2, True)
9371: stepName = "helpers.PlaneAlign"
9372: relation7 = PlaneAlign(doc, occurrence5, "XY", occurrence2, "XY", True, 0.035, -0.04, 0.0, True)
9373: stepName = "occurrence5.PutTransform"
9374: occurrence5.PutTransform(0.0, 0.0, 0.035, 0, 0, 0.7853981633974483)
9375: stepName = "helpers.CheckJoint"
9376: CheckJoint(axial6, "axialz", 0.0, 0.0, True)
9377: stepName = "helpers.CheckJoint"
9378: CheckJoint(relation7, "ranged", -0.04, 0.0, True)
9379: stepName = "helpers.CheckFree"
9380: CheckFree(occurrence5, "block", "Z", "Z")
9381: stepName = "helpers.CheckPlacements"
9382: array181 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, 35.0, 0.707107, -0.707107, 0.0, 0.707107, 0.707107, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9383: CheckPlacements(doc, array181)
9384: stepName = "helpers.CheckAssembly"
9385: CheckAssembly(doc, 2, 3, 2)
            Case "A18a"
9387: stepName = "helpers.Dependency"
9388: filename1 = Dependency("P01a")
9389: stepName = "doc.Occurrences.AddByFilename"
9390: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9391: stepName = "helpers.ClearInitialRelations"
9392: ClearInitialRelations(occurrence2)
9393: stepName = "occurrence2.PutTransform"
9394: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9395: stepName = "doc.Relations3d.AddGround"
9396: ground3 = doc.Relations3d.AddGround(occurrence2)
9397: stepName = "helpers.Dependency"
9398: filename4 = Dependency("P01a")
9399: stepName = "doc.Occurrences.AddByFilename"
9400: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9401: stepName = "helpers.ClearInitialRelations"
9402: ClearInitialRelations(occurrence5)
9403: stepName = "occurrence5.PutTransform"
9404: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
9405: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9406: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9407: stepName = "helpers.FaceAt"
9408: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9409: stepName = "doc.CreateReference"
9410: reference8 = doc.CreateReference(occurrence5, face7)
9411: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9412: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9413: stepName = "helpers.FaceAt"
9414: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9415: stepName = "doc.CreateReference"
9416: reference11 = doc.CreateReference(occurrence2, face10)
9417: stepName = "doc.Relations3d.AddPlanar"
9418: array182 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9419: array183 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9420: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array182, array183)
9421: stepName = "relation12.FixedOffset"
9422: relation12.FixedOffset = True
9423: stepName = "relation12.Offset"
9424: relation12.Offset = 0.0
9425: stepName = "relation12.NormalsAligned"
9426: relation12.NormalsAligned = False
9427: stepName = "helpers.CardNote"
9428: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9429: stepName = "occurrence5.PutTransform"
9430: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
9431: stepName = "helpers.CheckJoint"
9432: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9433: stepName = "helpers.CheckFree"
9434: CheckFree(occurrence5, "block2", "Z", "XY")
9435: stepName = "helpers.CheckPlacements"
9436: array184 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9437: CheckPlacements(doc, array184)
9438: stepName = "helpers.CheckAssembly"
9439: CheckAssembly(doc, 2, 2, 1)
            Case "A18b"
9441: stepName = "helpers.Dependency"
9442: filename1 = Dependency("P01a")
9443: stepName = "doc.Occurrences.AddByFilename"
9444: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9445: stepName = "helpers.ClearInitialRelations"
9446: ClearInitialRelations(occurrence2)
9447: stepName = "occurrence2.PutTransform"
9448: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9449: stepName = "doc.Relations3d.AddGround"
9450: ground3 = doc.Relations3d.AddGround(occurrence2)
9451: stepName = "helpers.Dependency"
9452: filename4 = Dependency("P01a")
9453: stepName = "doc.Occurrences.AddByFilename"
9454: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9455: stepName = "helpers.ClearInitialRelations"
9456: ClearInitialRelations(occurrence5)
9457: stepName = "occurrence5.PutTransform"
9458: occurrence5.PutTransform(0.015, 0.005, 0.01, 0, 0, 0.5235987755982988)
9459: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9460: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9461: stepName = "helpers.FaceAt"
9462: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9463: stepName = "doc.CreateReference"
9464: reference8 = doc.CreateReference(occurrence5, face7)
9465: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9466: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9467: stepName = "helpers.FaceAt"
9468: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9469: stepName = "doc.CreateReference"
9470: reference11 = doc.CreateReference(occurrence2, face10)
9471: stepName = "doc.Relations3d.AddPlanar"
9472: array185 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9473: array186 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9474: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array185, array186)
9475: stepName = "relation12.FixedOffset"
9476: relation12.FixedOffset = True
9477: stepName = "relation12.Offset"
9478: relation12.Offset = 0.0
9479: stepName = "relation12.NormalsAligned"
9480: relation12.NormalsAligned = False
9481: stepName = "helpers.CardNote"
9482: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9483: stepName = "occurrence5.PutTransform"
9484: occurrence5.PutTransform(0.015, 0.005, 0.01, 0, 0, 0.5235987755982988)
9485: stepName = "helpers.CheckJoint"
9486: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9487: stepName = "helpers.CheckFree"
9488: CheckFree(occurrence5, "block2", "Z", "XY")
9489: stepName = "helpers.CheckPlacements"
9490: array187 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 15.0, 5.0, 10.0, 0.866025, -0.5, 0.0, 0.5, 0.866025, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9491: CheckPlacements(doc, array187)
9492: stepName = "helpers.CheckAssembly"
9493: CheckAssembly(doc, 2, 2, 1)
            Case "A18c"
9495: stepName = "helpers.Dependency"
9496: filename1 = Dependency("P01a")
9497: stepName = "doc.Occurrences.AddByFilename"
9498: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9499: stepName = "helpers.ClearInitialRelations"
9500: ClearInitialRelations(occurrence2)
9501: stepName = "occurrence2.PutTransform"
9502: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9503: stepName = "doc.Relations3d.AddGround"
9504: ground3 = doc.Relations3d.AddGround(occurrence2)
9505: stepName = "helpers.Dependency"
9506: filename4 = Dependency("P01a")
9507: stepName = "doc.Occurrences.AddByFilename"
9508: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9509: stepName = "helpers.ClearInitialRelations"
9510: ClearInitialRelations(occurrence5)
9511: stepName = "occurrence5.PutTransform"
9512: occurrence5.PutTransform(0.02, -0.02, 0.01, 0, 0, 1.5707963267948966)
9513: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9514: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9515: stepName = "helpers.FaceAt"
9516: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9517: stepName = "doc.CreateReference"
9518: reference8 = doc.CreateReference(occurrence5, face7)
9519: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9520: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9521: stepName = "helpers.FaceAt"
9522: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9523: stepName = "doc.CreateReference"
9524: reference11 = doc.CreateReference(occurrence2, face10)
9525: stepName = "doc.Relations3d.AddPlanar"
9526: array188 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9527: array189 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9528: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array188, array189)
9529: stepName = "relation12.FixedOffset"
9530: relation12.FixedOffset = True
9531: stepName = "relation12.Offset"
9532: relation12.Offset = 0.0
9533: stepName = "relation12.NormalsAligned"
9534: relation12.NormalsAligned = False
9535: stepName = "helpers.CardNote"
9536: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9537: stepName = "occurrence5.PutTransform"
9538: occurrence5.PutTransform(0.02, -0.02, 0.01, 0, 0, 1.5707963267948966)
9539: stepName = "helpers.CheckJoint"
9540: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9541: stepName = "helpers.CheckFree"
9542: CheckFree(occurrence5, "block2", "Z", "XY")
9543: stepName = "helpers.CheckPlacements"
9544: array190 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 20.0, -20.0, 10.0, 0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9545: CheckPlacements(doc, array190)
9546: stepName = "helpers.CheckAssembly"
9547: CheckAssembly(doc, 2, 2, 1)
            Case "A19a"
9549: stepName = "helpers.Dependency"
9550: filename1 = Dependency("P01a")
9551: stepName = "doc.Occurrences.AddByFilename"
9552: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9553: stepName = "helpers.ClearInitialRelations"
9554: ClearInitialRelations(occurrence2)
9555: stepName = "occurrence2.PutTransform"
9556: occurrence2.PutTransform(0.0, 0.0, -0.01, 0, 0, 0)
9557: stepName = "doc.Relations3d.AddGround"
9558: ground3 = doc.Relations3d.AddGround(occurrence2)
9559: stepName = "helpers.Dependency"
9560: filename4 = Dependency("P16a")
9561: stepName = "doc.Occurrences.AddByFilename"
9562: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9563: stepName = "helpers.ClearInitialRelations"
9564: ClearInitialRelations(occurrence5)
9565: stepName = "occurrence5.PutTransform"
9566: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9567: stepName = "helpers.BallJoint"
9568: BallJoint(doc, occurrence5, occurrence2, 0.0025, 0.0, 0.0, 0.0, 0.0, 0.01)
9569: stepName = "occurrence5.PutTransform"
9570: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9571: stepName = "helpers.CheckFree"
9572: CheckFree(occurrence5, "pin", "XYZ", "")
9573: stepName = "helpers.CheckPlacements"
9574: array191 = TypedArray("Double", New Object() {0.0, 0.0, -10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9575: CheckPlacements(doc, array191)
9576: stepName = "helpers.CheckAssembly"
9577: CheckAssembly(doc, 2, 4, 3)
            Case "A19b"
9579: stepName = "helpers.Dependency"
9580: filename1 = Dependency("P01a")
9581: stepName = "doc.Occurrences.AddByFilename"
9582: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9583: stepName = "helpers.ClearInitialRelations"
9584: ClearInitialRelations(occurrence2)
9585: stepName = "occurrence2.PutTransform"
9586: occurrence2.PutTransform(0.0, 0.0, -0.01, 0, 0, 0)
9587: stepName = "doc.Relations3d.AddGround"
9588: ground3 = doc.Relations3d.AddGround(occurrence2)
9589: stepName = "helpers.Dependency"
9590: filename4 = Dependency("P16a")
9591: stepName = "doc.Occurrences.AddByFilename"
9592: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9593: stepName = "helpers.ClearInitialRelations"
9594: ClearInitialRelations(occurrence5)
9595: stepName = "occurrence5.PutTransform"
9596: occurrence5.PutTransform(0.0, 0.0, 0.0, 0.5235987755982988, 0, 0)
9597: stepName = "helpers.BallJoint"
9598: BallJoint(doc, occurrence5, occurrence2, 0.0025, 0.0, 0.0, 0.0, 0.0, 0.01)
9599: stepName = "occurrence5.PutTransform"
9600: occurrence5.PutTransform(0.0, 0.0, 0.0, 0.5235987755982988, 0, 0)
9601: stepName = "helpers.CheckFree"
9602: CheckFree(occurrence5, "pin", "XYZ", "")
9603: stepName = "helpers.CheckPlacements"
9604: array192 = TypedArray("Double", New Object() {0.0, 0.0, -10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.866025, -0.5, 0.0, 0.5, 0.866025, 1.0, 0.0})
9605: CheckPlacements(doc, array192)
9606: stepName = "helpers.CheckAssembly"
9607: CheckAssembly(doc, 2, 4, 3)
            Case "A19c"
9609: stepName = "helpers.Dependency"
9610: filename1 = Dependency("P01a")
9611: stepName = "doc.Occurrences.AddByFilename"
9612: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9613: stepName = "helpers.ClearInitialRelations"
9614: ClearInitialRelations(occurrence2)
9615: stepName = "occurrence2.PutTransform"
9616: occurrence2.PutTransform(0.0, 0.0, -0.01, 0, 0, 0)
9617: stepName = "doc.Relations3d.AddGround"
9618: ground3 = doc.Relations3d.AddGround(occurrence2)
9619: stepName = "helpers.Dependency"
9620: filename4 = Dependency("P16a")
9621: stepName = "doc.Occurrences.AddByFilename"
9622: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9623: stepName = "helpers.ClearInitialRelations"
9624: ClearInitialRelations(occurrence5)
9625: stepName = "occurrence5.PutTransform"
9626: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0.7853981633974483, 0)
9627: stepName = "helpers.BallJoint"
9628: BallJoint(doc, occurrence5, occurrence2, 0.0025, 0.0, 0.0, 0.0, 0.0, 0.01)
9629: stepName = "helpers.CardNote"
9630: CardNote("no limit stored: Solid Edge stores no rotation, cone or in-plane limit through its API")
9631: stepName = "occurrence5.PutTransform"
9632: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0.7853981633974483, 0)
9633: stepName = "helpers.CheckFree"
9634: CheckFree(occurrence5, "pin", "XYZ", "")
9635: stepName = "helpers.CheckPlacements"
9636: array193 = TypedArray("Double", New Object() {0.0, 0.0, -10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 0.0, 0.707107, 0.0, 0.707107, 0.0, 1.0, 0.0, -0.707107, 0.0, 0.707107, 1.0, 0.0})
9637: CheckPlacements(doc, array193)
9638: stepName = "helpers.CheckAssembly"
9639: CheckAssembly(doc, 2, 4, 3)
            Case "A20a"
9641: stepName = "helpers.Dependency"
9642: filename1 = Dependency("P04a")
9643: stepName = "doc.Occurrences.AddByFilename"
9644: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9645: stepName = "helpers.ClearInitialRelations"
9646: ClearInitialRelations(occurrence2)
9647: stepName = "occurrence2.PutTransform"
9648: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9649: stepName = "doc.Relations3d.AddGround"
9650: ground3 = doc.Relations3d.AddGround(occurrence2)
9651: stepName = "helpers.MirrorOccurrence"
9652: occurrence4 = MirrorOccurrence(doc, occurrence2, "X", 0.02)
9653: stepName = "helpers.CheckPlacements"
9654: array194 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 40.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0})
9655: CheckPlacements(doc, array194)
9656: stepName = "helpers.CheckProbes"
9657: array195 = TypedArray("Double", New Object() {9.9, 14.9, 5.0, 0.0, 30.1, 14.9, 5.0, 0.0, 49.9, 14.9, 5.0, 1.0})
9658: CheckProbes(doc, array195)
9659: stepName = "helpers.CheckAssembly"
9660: CheckAssembly(doc, 2, 1, 0)
            Case "A20b"
9662: stepName = "helpers.Dependency"
9663: filename1 = Dependency("P04a")
9664: stepName = "doc.Occurrences.AddByFilename"
9665: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9666: stepName = "helpers.ClearInitialRelations"
9667: ClearInitialRelations(occurrence2)
9668: stepName = "occurrence2.PutTransform"
9669: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9670: stepName = "doc.Relations3d.AddGround"
9671: ground3 = doc.Relations3d.AddGround(occurrence2)
9672: stepName = "helpers.MirrorOccurrence"
9673: occurrence4 = MirrorOccurrence(doc, occurrence2, "Y", 0.04)
9674: stepName = "helpers.CheckPlacements"
9675: array196 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 80.0, 0.0, 1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0})
9676: CheckPlacements(doc, array196)
9677: stepName = "helpers.CheckProbes"
9678: array197 = TypedArray("Double", New Object() {9.9, 14.9, 5.0, 0.0, 9.9, 65.1, 5.0, 0.0, 9.9, 94.9, 5.0, 1.0})
9679: CheckProbes(doc, array197)
9680: stepName = "helpers.CheckAssembly"
9681: CheckAssembly(doc, 2, 1, 0)
            Case "A20c"
9683: stepName = "helpers.Dependency"
9684: filename1 = Dependency("P04a")
9685: stepName = "doc.Occurrences.AddByFilename"
9686: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9687: stepName = "helpers.ClearInitialRelations"
9688: ClearInitialRelations(occurrence2)
9689: stepName = "occurrence2.PutTransform"
9690: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9691: stepName = "doc.Relations3d.AddGround"
9692: ground3 = doc.Relations3d.AddGround(occurrence2)
9693: stepName = "helpers.MirroredPartFile"
9694: filename4 = MirroredPartFile(doc, "P04a", "P04a-mirrored", "YZ")
9695: stepName = "doc.Occurrences.AddByFilename"
9696: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9697: stepName = "helpers.ClearInitialRelations"
9698: ClearInitialRelations(occurrence5)
9699: stepName = "occurrence5.PutTransform"
9700: occurrence5.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9701: stepName = "helpers.CheckPlacements"
9702: array198 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0})
9703: CheckPlacements(doc, array198)
9704: stepName = "helpers.CheckProbes"
9705: array199 = TypedArray("Double", New Object() {9.9, 14.9, 5.0, 0.0, 30.1, 14.9, 5.0, 0.0, 49.9, 14.9, 5.0, 1.0})
9706: CheckProbes(doc, array199)
9707: stepName = "helpers.CheckAssembly"
9708: CheckAssembly(doc, 2, 1, 0)
            Case "A21a"
9710: stepName = "helpers.SubAssemblyFile"
9711: filename1 = SubAssemblyFile(doc, "A21a/A21-pair", "A21-pair")
9712: stepName = "doc.Occurrences.AddByFilename"
9713: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9714: stepName = "helpers.ClearInitialRelations"
9715: ClearInitialRelations(occurrence2)
9716: stepName = "occurrence2.PutTransform"
9717: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9718: stepName = "doc.Relations3d.AddGround"
9719: ground3 = doc.Relations3d.AddGround(occurrence2)
9720: stepName = "helpers.PatternOccurrence"
9721: PatternOccurrence(doc, occurrence2, "linear", 3, 0.04, "X")
9722: stepName = "helpers.CheckPlacements"
9723: array200 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 80.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 80.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9724: CheckPlacements(doc, array200)
9725: stepName = "helpers.CheckDistinctOccurrences"
9726: CheckDistinctOccurrences(doc, 3)
9727: stepName = "helpers.CheckAssembly"
9728: CheckAssembly(doc, -1, 1, 0)
            Case "A21b"
9730: stepName = "helpers.SubAssemblyFile"
9731: filename1 = SubAssemblyFile(doc, "A21b/A21-pair", "A21-pair")
9732: stepName = "doc.Occurrences.AddByFilename"
9733: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9734: stepName = "helpers.ClearInitialRelations"
9735: ClearInitialRelations(occurrence2)
9736: stepName = "occurrence2.PutTransform"
9737: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9738: stepName = "doc.Relations3d.AddGround"
9739: ground3 = doc.Relations3d.AddGround(occurrence2)
9740: stepName = "helpers.PatternOccurrence"
9741: PatternOccurrence(doc, occurrence2, "linear", 2, 0.025, "X")
9742: stepName = "helpers.CheckPlacements"
9743: array201 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 25.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 25.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9744: CheckPlacements(doc, array201)
9745: stepName = "helpers.CheckDistinctOccurrences"
9746: CheckDistinctOccurrences(doc, 2)
9747: stepName = "helpers.CheckAssembly"
9748: CheckAssembly(doc, -1, 1, 0)
            Case "A21c"
9750: stepName = "helpers.SubAssemblyFile"
9751: filename1 = SubAssemblyFile(doc, "A21c/A21-pair", "A21-pair")
9752: stepName = "doc.Occurrences.AddByFilename"
9753: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9754: stepName = "helpers.ClearInitialRelations"
9755: ClearInitialRelations(occurrence2)
9756: stepName = "occurrence2.PutTransform"
9757: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9758: stepName = "doc.Relations3d.AddGround"
9759: ground3 = doc.Relations3d.AddGround(occurrence2)
9760: stepName = "helpers.PatternOccurrence"
9761: PatternOccurrence(doc, occurrence2, "linear", 3, 0.04, "Y")
9762: stepName = "helpers.CheckPlacements"
9763: array202 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 40.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 40.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 80.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 80.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9764: CheckPlacements(doc, array202)
9765: stepName = "helpers.CheckDistinctOccurrences"
9766: CheckDistinctOccurrences(doc, 3)
9767: stepName = "helpers.CheckAssembly"
9768: CheckAssembly(doc, -1, 1, 0)
            Case "A22a"
9770: stepName = "helpers.SubAssemblyFile"
9771: filename1 = SubAssemblyFile(doc, "A22a/A21-pair", "A21-pair")
9772: stepName = "doc.Occurrences.AddByFilename"
9773: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9774: stepName = "helpers.ClearInitialRelations"
9775: ClearInitialRelations(occurrence2)
9776: stepName = "occurrence2.PutTransform"
9777: occurrence2.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9778: stepName = "doc.Relations3d.AddGround"
9779: ground3 = doc.Relations3d.AddGround(occurrence2)
9780: stepName = "helpers.PatternOccurrence"
9781: PatternOccurrence(doc, occurrence2, "circular", 3, 2.0943951023931953, "Z")
9782: stepName = "helpers.CheckPlacements"
9783: array203 = TypedArray("Double", New Object() {40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, -20.0, 34.641016, 0.0, -0.5, -0.866025, 0.0, 0.866025, -0.5, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, -20.0, 34.641016, 10.0, -0.5, -0.866025, 0.0, 0.866025, -0.5, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, -20.0, -34.641016, 0.0, -0.5, 0.866025, 0.0, -0.866025, -0.5, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, -20.0, -34.641016, 10.0, -0.5, 0.866025, 0.0, -0.866025, -0.5, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9784: CheckPlacements(doc, array203)
9785: stepName = "helpers.CheckDistinctOccurrences"
9786: CheckDistinctOccurrences(doc, 3)
9787: stepName = "helpers.CheckAssembly"
9788: CheckAssembly(doc, -1, 1, 0)
            Case "A22b"
9790: stepName = "helpers.SubAssemblyFile"
9791: filename1 = SubAssemblyFile(doc, "A22b/A21-pair", "A21-pair")
9792: stepName = "doc.Occurrences.AddByFilename"
9793: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9794: stepName = "helpers.ClearInitialRelations"
9795: ClearInitialRelations(occurrence2)
9796: stepName = "occurrence2.PutTransform"
9797: occurrence2.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9798: stepName = "doc.Relations3d.AddGround"
9799: ground3 = doc.Relations3d.AddGround(occurrence2)
9800: stepName = "helpers.PatternOccurrence"
9801: PatternOccurrence(doc, occurrence2, "circular", 2, 3.141592653589793, "Z")
9802: stepName = "helpers.CheckPlacements"
9803: array204 = TypedArray("Double", New Object() {40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, -40.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, -40.0, 0.0, 10.0, -1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9804: CheckPlacements(doc, array204)
9805: stepName = "helpers.CheckDistinctOccurrences"
9806: CheckDistinctOccurrences(doc, 2)
9807: stepName = "helpers.CheckAssembly"
9808: CheckAssembly(doc, -1, 1, 0)
            Case "A23a"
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
9827: occurrence5.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9828: stepName = "helpers.CardNote"
9829: CardNote("every part is already its own file link: placed from P01a.par and P16a.par")
9830: stepName = "helpers.CheckFree"
9831: CheckFree(occurrence5, "pin", "XYZ", "XYZ")
9832: stepName = "helpers.CheckPlacements"
9833: array205 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9834: CheckPlacements(doc, array205)
9835: stepName = "helpers.CheckAssembly"
9836: CheckAssembly(doc, 2, 1, 0)
            Case "A23c"
9838: stepName = "helpers.Dependency"
9839: filename2 = Dependency("P01a")
9840: stepName = "helpers.CopyPartFile"
9841: filename1 = CopyPartFile(filename2, "A23c-P01a")
9842: stepName = "doc.Occurrences.AddByFilename"
9843: occurrence3 = doc.Occurrences.AddByFilename(filename1)
9844: stepName = "helpers.ClearInitialRelations"
9845: ClearInitialRelations(occurrence3)
9846: stepName = "occurrence3.PutTransform"
9847: occurrence3.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9848: stepName = "doc.Relations3d.AddGround"
9849: ground4 = doc.Relations3d.AddGround(occurrence3)
9850: stepName = "helpers.Dependency"
9851: filename5 = Dependency("P16a")
9852: stepName = "doc.Occurrences.AddByFilename"
9853: occurrence6 = doc.Occurrences.AddByFilename(filename5)
9854: stepName = "helpers.ClearInitialRelations"
9855: ClearInitialRelations(occurrence6)
9856: stepName = "occurrence6.PutTransform"
9857: occurrence6.PutTransform(0.04, 0.0, 0.0, 0, 0, 0)
9858: stepName = "helpers.EditPartHeight"
9859: EditPartHeight(doc, occurrence3, 0.012)
9860: stepName = "helpers.CardNote"
9861: CardNote("every part is already its own file link: placed from A23c-P01a.par and P16a.par")
9862: stepName = "helpers.CheckFree"
9863: CheckFree(occurrence6, "pin", "XYZ", "XYZ")
9864: stepName = "helpers.CheckPlacements"
9865: array206 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 40.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9866: CheckPlacements(doc, array206)
9867: stepName = "helpers.CheckProbes"
9868: array207 = TypedArray("Double", New Object() {0.0, 0.0, 11.0, 1.0, 0.0, 0.0, 13.0, 0.0})
9869: CheckProbes(doc, array207)
9870: stepName = "helpers.CheckAssembly"
9871: CheckAssembly(doc, 2, 1, 0)
            Case "A24a"
9873: stepName = "helpers.SubAssemblyFile"
9874: filename1 = SubAssemblyFile(doc, "A24a/A24-pair", "A24-pair")
9875: stepName = "doc.Occurrences.AddByFilename"
9876: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9877: stepName = "helpers.ClearInitialRelations"
9878: ClearInitialRelations(occurrence2)
9879: stepName = "occurrence2.PutTransform"
9880: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9881: stepName = "doc.Relations3d.AddGround"
9882: ground3 = doc.Relations3d.AddGround(occurrence2)
9883: stepName = "doc.Occurrences.AddByFilename"
9884: occurrence4 = doc.Occurrences.AddByFilename(filename1)
9885: stepName = "helpers.ClearInitialRelations"
9886: ClearInitialRelations(occurrence4)
9887: stepName = "occurrence4.PutTransform"
9888: occurrence4.PutTransform(0.05, 0.0, 0.0, 0, 0, 0)
9889: stepName = "doc.Relations3d.AddGround"
9890: ground5 = doc.Relations3d.AddGround(occurrence4)
9891: stepName = "helpers.SetFlexible"
9892: SetFlexible(doc, occurrence4)
9893: stepName = "helpers.MoveSubOccurrence"
9894: MoveSubOccurrence(occurrence4, 2, 0.006, 0.0, 0.0)
9895: stepName = "helpers.CheckFreeInSub"
9896: CheckFreeInSub(occurrence2, 2, "pair1/pin", "", "")
9897: stepName = "helpers.CheckFreeInSub"
9898: CheckFreeInSub(occurrence4, 2, "pair2/pin", "Z", "XY")
9899: stepName = "helpers.CheckPlacements"
9900: array208 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 50.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 56.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9901: CheckPlacements(doc, array208)
9902: stepName = "helpers.CheckAssembly"
9903: CheckAssembly(doc, 2, 2, 0)
            Case "A24b"
9905: stepName = "helpers.SubAssemblyFile"
9906: filename1 = SubAssemblyFile(doc, "A24b/A24-pair", "A24-pair")
9907: stepName = "doc.Occurrences.AddByFilename"
9908: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9909: stepName = "helpers.ClearInitialRelations"
9910: ClearInitialRelations(occurrence2)
9911: stepName = "occurrence2.PutTransform"
9912: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9913: stepName = "doc.Relations3d.AddGround"
9914: ground3 = doc.Relations3d.AddGround(occurrence2)
9915: stepName = "doc.Occurrences.AddByFilename"
9916: occurrence4 = doc.Occurrences.AddByFilename(filename1)
9917: stepName = "helpers.ClearInitialRelations"
9918: ClearInitialRelations(occurrence4)
9919: stepName = "occurrence4.PutTransform"
9920: occurrence4.PutTransform(0.05, 0.0, 0.0, 0, 0, 0)
9921: stepName = "doc.Relations3d.AddGround"
9922: ground5 = doc.Relations3d.AddGround(occurrence4)
9923: stepName = "helpers.SetFlexible"
9924: SetFlexible(doc, occurrence2)
9925: stepName = "helpers.MoveSubOccurrence"
9926: MoveSubOccurrence(occurrence2, 2, -0.006, 0.0, 0.0)
9927: stepName = "helpers.SetFlexible"
9928: SetFlexible(doc, occurrence4)
9929: stepName = "helpers.MoveSubOccurrence"
9930: MoveSubOccurrence(occurrence4, 2, 0.006, 0.0, 0.0)
9931: stepName = "helpers.CheckFreeInSub"
9932: CheckFreeInSub(occurrence2, 2, "pair1/pin", "Z", "XY")
9933: stepName = "helpers.CheckFreeInSub"
9934: CheckFreeInSub(occurrence4, 2, "pair2/pin", "Z", "XY")
9935: stepName = "helpers.CheckPlacements"
9936: array209 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, -6.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 50.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 56.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9937: CheckPlacements(doc, array209)
9938: stepName = "helpers.CheckAssembly"
9939: CheckAssembly(doc, 2, 2, 0)
            Case "A25a"
9941: stepName = "helpers.Dependency"
9942: filename1 = Dependency("P01a")
9943: stepName = "doc.Occurrences.AddByFilename"
9944: occurrence2 = doc.Occurrences.AddByFilename(filename1)
9945: stepName = "helpers.ClearInitialRelations"
9946: ClearInitialRelations(occurrence2)
9947: stepName = "occurrence2.PutTransform"
9948: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
9949: stepName = "doc.Relations3d.AddGround"
9950: ground3 = doc.Relations3d.AddGround(occurrence2)
9951: stepName = "helpers.Dependency"
9952: filename4 = Dependency("P16a")
9953: stepName = "doc.Occurrences.AddByFilename"
9954: occurrence5 = doc.Occurrences.AddByFilename(filename4)
9955: stepName = "helpers.ClearInitialRelations"
9956: ClearInitialRelations(occurrence5)
9957: stepName = "occurrence5.PutTransform"
9958: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
9959: stepName = "occurrence5.OccurrenceDocument.Models.Item"
9960: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
9961: stepName = "helpers.FaceAt"
9962: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
9963: stepName = "doc.CreateReference"
9964: reference8 = doc.CreateReference(occurrence5, face7)
9965: stepName = "occurrence2.OccurrenceDocument.Models.Item"
9966: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
9967: stepName = "helpers.FaceAt"
9968: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
9969: stepName = "doc.CreateReference"
9970: reference11 = doc.CreateReference(occurrence2, face10)
9971: stepName = "doc.Relations3d.AddPlanar"
9972: array210 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
9973: array211 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
9974: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array210, array211)
9975: stepName = "relation12.FixedOffset"
9976: relation12.FixedOffset = True
9977: stepName = "relation12.Offset"
9978: relation12.Offset = 0.0
9979: stepName = "relation12.NormalsAligned"
9980: relation12.NormalsAligned = False
9981: stepName = "helpers.Dependency"
9982: filename13 = Dependency("P02a")
9983: stepName = "doc.Occurrences.AddByFilename"
9984: occurrence14 = doc.Occurrences.AddByFilename(filename13)
9985: stepName = "helpers.ClearInitialRelations"
9986: ClearInitialRelations(occurrence14)
9987: stepName = "occurrence14.PutTransform"
9988: occurrence14.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
9989: stepName = "doc.Relations3d.AddGround"
9990: ground15 = doc.Relations3d.AddGround(occurrence14)
9991: stepName = "helpers.CheckJoint"
9992: CheckJoint(relation12, "planar", 0.0, 0.0, False)
9993: stepName = "helpers.CheckFree"
9994: CheckFree(occurrence5, "pin", "Z", "XY")
9995: stepName = "helpers.CheckPlacements"
9996: array212 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
9997: CheckPlacements(doc, array212)
9998: stepName = "helpers.CheckAssembly"
9999: CheckAssembly(doc, 3, 3, 1)
            Case "A25b"
10001: stepName = "helpers.Dependency"
10002: filename1 = Dependency("P01a")
10003: stepName = "doc.Occurrences.AddByFilename"
10004: occurrence2 = doc.Occurrences.AddByFilename(filename1)
10005: stepName = "helpers.ClearInitialRelations"
10006: ClearInitialRelations(occurrence2)
10007: stepName = "occurrence2.PutTransform"
10008: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
10009: stepName = "doc.Relations3d.AddGround"
10010: ground3 = doc.Relations3d.AddGround(occurrence2)
10011: stepName = "helpers.Dependency"
10012: filename4 = Dependency("P16a")
10013: stepName = "doc.Occurrences.AddByFilename"
10014: occurrence5 = doc.Occurrences.AddByFilename(filename4)
10015: stepName = "helpers.ClearInitialRelations"
10016: ClearInitialRelations(occurrence5)
10017: stepName = "occurrence5.PutTransform"
10018: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
10019: stepName = "occurrence5.OccurrenceDocument.Models.Item"
10020: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
10021: stepName = "helpers.FaceAt"
10022: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
10023: stepName = "doc.CreateReference"
10024: reference8 = doc.CreateReference(occurrence5, face7)
10025: stepName = "occurrence2.OccurrenceDocument.Models.Item"
10026: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
10027: stepName = "helpers.FaceAt"
10028: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
10029: stepName = "doc.CreateReference"
10030: reference11 = doc.CreateReference(occurrence2, face10)
10031: stepName = "doc.Relations3d.AddPlanar"
10032: array213 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
10033: array214 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
10034: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array213, array214)
10035: stepName = "relation12.FixedOffset"
10036: relation12.FixedOffset = True
10037: stepName = "relation12.Offset"
10038: relation12.Offset = 0.0
10039: stepName = "relation12.NormalsAligned"
10040: relation12.NormalsAligned = False
10041: stepName = "helpers.Dependency"
10042: filename13 = Dependency("P02a")
10043: stepName = "doc.Occurrences.AddByFilename"
10044: occurrence14 = doc.Occurrences.AddByFilename(filename13)
10045: stepName = "helpers.ClearInitialRelations"
10046: ClearInitialRelations(occurrence14)
10047: stepName = "occurrence14.PutTransform"
10048: occurrence14.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
10049: stepName = "doc.Relations3d.AddGround"
10050: ground15 = doc.Relations3d.AddGround(occurrence14)
10051: stepName = "helpers.SuppressOccurrence"
10052: SuppressOccurrence(occurrence5, True)
10053: stepName = "helpers.CheckPlacements"
10054: array215 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10055: CheckPlacements(doc, array215)
10056: stepName = "helpers.CheckAssembly"
10057: CheckAssembly(doc, 2, 3, 0)
            Case "A25c"
10059: stepName = "helpers.Dependency"
10060: filename1 = Dependency("P01a")
10061: stepName = "doc.Occurrences.AddByFilename"
10062: occurrence2 = doc.Occurrences.AddByFilename(filename1)
10063: stepName = "helpers.ClearInitialRelations"
10064: ClearInitialRelations(occurrence2)
10065: stepName = "occurrence2.PutTransform"
10066: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
10067: stepName = "doc.Relations3d.AddGround"
10068: ground3 = doc.Relations3d.AddGround(occurrence2)
10069: stepName = "helpers.Dependency"
10070: filename4 = Dependency("P16a")
10071: stepName = "doc.Occurrences.AddByFilename"
10072: occurrence5 = doc.Occurrences.AddByFilename(filename4)
10073: stepName = "helpers.ClearInitialRelations"
10074: ClearInitialRelations(occurrence5)
10075: stepName = "occurrence5.PutTransform"
10076: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
10077: stepName = "occurrence5.OccurrenceDocument.Models.Item"
10078: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
10079: stepName = "helpers.FaceAt"
10080: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
10081: stepName = "doc.CreateReference"
10082: reference8 = doc.CreateReference(occurrence5, face7)
10083: stepName = "occurrence2.OccurrenceDocument.Models.Item"
10084: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
10085: stepName = "helpers.FaceAt"
10086: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
10087: stepName = "doc.CreateReference"
10088: reference11 = doc.CreateReference(occurrence2, face10)
10089: stepName = "doc.Relations3d.AddPlanar"
10090: array216 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
10091: array217 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
10092: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array216, array217)
10093: stepName = "relation12.FixedOffset"
10094: relation12.FixedOffset = True
10095: stepName = "relation12.Offset"
10096: relation12.Offset = 0.0
10097: stepName = "relation12.NormalsAligned"
10098: relation12.NormalsAligned = False
10099: stepName = "helpers.Dependency"
10100: filename13 = Dependency("P02a")
10101: stepName = "doc.Occurrences.AddByFilename"
10102: occurrence14 = doc.Occurrences.AddByFilename(filename13)
10103: stepName = "helpers.ClearInitialRelations"
10104: ClearInitialRelations(occurrence14)
10105: stepName = "occurrence14.PutTransform"
10106: occurrence14.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
10107: stepName = "doc.Relations3d.AddGround"
10108: ground15 = doc.Relations3d.AddGround(occurrence14)
10109: stepName = "helpers.SuppressOccurrence"
10110: SuppressOccurrence(occurrence14, True)
10111: stepName = "helpers.CheckJoint"
10112: CheckJoint(relation12, "planar", 0.0, 0.0, False)
10113: stepName = "helpers.CheckFree"
10114: CheckFree(occurrence5, "pin", "Z", "XY")
10115: stepName = "helpers.CheckPlacements"
10116: array218 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10117: CheckPlacements(doc, array218)
10118: stepName = "helpers.CheckAssembly"
10119: CheckAssembly(doc, 2, 3, 1)
            Case "A25d"
10121: stepName = "helpers.Dependency"
10122: filename1 = Dependency("P01a")
10123: stepName = "doc.Occurrences.AddByFilename"
10124: occurrence2 = doc.Occurrences.AddByFilename(filename1)
10125: stepName = "helpers.ClearInitialRelations"
10126: ClearInitialRelations(occurrence2)
10127: stepName = "occurrence2.PutTransform"
10128: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
10129: stepName = "doc.Relations3d.AddGround"
10130: ground3 = doc.Relations3d.AddGround(occurrence2)
10131: stepName = "helpers.Dependency"
10132: filename4 = Dependency("P16a")
10133: stepName = "doc.Occurrences.AddByFilename"
10134: occurrence5 = doc.Occurrences.AddByFilename(filename4)
10135: stepName = "helpers.ClearInitialRelations"
10136: ClearInitialRelations(occurrence5)
10137: stepName = "occurrence5.PutTransform"
10138: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
10139: stepName = "occurrence5.OccurrenceDocument.Models.Item"
10140: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
10141: stepName = "helpers.FaceAt"
10142: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
10143: stepName = "doc.CreateReference"
10144: reference8 = doc.CreateReference(occurrence5, face7)
10145: stepName = "occurrence2.OccurrenceDocument.Models.Item"
10146: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
10147: stepName = "helpers.FaceAt"
10148: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
10149: stepName = "doc.CreateReference"
10150: reference11 = doc.CreateReference(occurrence2, face10)
10151: stepName = "doc.Relations3d.AddPlanar"
10152: array219 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
10153: array220 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
10154: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array219, array220)
10155: stepName = "relation12.FixedOffset"
10156: relation12.FixedOffset = True
10157: stepName = "relation12.Offset"
10158: relation12.Offset = 0.0
10159: stepName = "relation12.NormalsAligned"
10160: relation12.NormalsAligned = False
10161: stepName = "helpers.Dependency"
10162: filename13 = Dependency("P02a")
10163: stepName = "doc.Occurrences.AddByFilename"
10164: occurrence14 = doc.Occurrences.AddByFilename(filename13)
10165: stepName = "helpers.ClearInitialRelations"
10166: ClearInitialRelations(occurrence14)
10167: stepName = "occurrence14.PutTransform"
10168: occurrence14.PutTransform(0.06, 0.0, 0.0, 0, 0, 0)
10169: stepName = "doc.Relations3d.AddGround"
10170: ground15 = doc.Relations3d.AddGround(occurrence14)
10171: stepName = "helpers.SuppressRelation"
10172: SuppressRelation(relation12)
10173: stepName = "helpers.CheckFree"
10174: CheckFree(occurrence5, "pin", "XYZ", "XYZ")
10175: stepName = "helpers.CheckPlacements"
10176: array221 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 60.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10177: CheckPlacements(doc, array221)
10178: stepName = "helpers.CheckAssembly"
10179: CheckAssembly(doc, 3, 3, 0)
            Case "A26a"
10181: stepName = "helpers.FamilyPartFile"
10182: filename1 = FamilyPartFile(doc, "A26-block", 0.02, 0.03, 0.01, 0.002)
10183: stepName = "helpers.PlaceFamilyMember"
10184: occurrence2 = PlaceFamilyMember(doc, filename1, "Tall")
10185: stepName = "helpers.ClearInitialRelations"
10186: ClearInitialRelations(occurrence2)
10187: stepName = "occurrence2.PutTransform"
10188: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
10189: stepName = "doc.Relations3d.AddGround"
10190: ground3 = doc.Relations3d.AddGround(occurrence2)
10191: stepName = "helpers.Dependency"
10192: filename4 = Dependency("P16a")
10193: stepName = "doc.Occurrences.AddByFilename"
10194: occurrence5 = doc.Occurrences.AddByFilename(filename4)
10195: stepName = "helpers.ClearInitialRelations"
10196: ClearInitialRelations(occurrence5)
10197: stepName = "occurrence5.PutTransform"
10198: occurrence5.PutTransform(0.0, 0.0, 0.012, 0, 0, 0)
10199: stepName = "occurrence5.OccurrenceDocument.Models.Item"
10200: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
10201: stepName = "helpers.FaceAt"
10202: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
10203: stepName = "doc.CreateReference"
10204: reference8 = doc.CreateReference(occurrence5, face7)
10205: stepName = "occurrence2.OccurrenceDocument.Models.Item"
10206: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
10207: stepName = "helpers.FaceAt"
10208: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.012, 0, 0, 1)
10209: stepName = "doc.CreateReference"
10210: reference11 = doc.CreateReference(occurrence2, face10)
10211: stepName = "doc.Relations3d.AddPlanar"
10212: array222 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
10213: array223 = TypedArray("Double", New Object() {0.0, 0.0, 0.012})
10214: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array222, array223)
10215: stepName = "relation12.FixedOffset"
10216: relation12.FixedOffset = True
10217: stepName = "relation12.Offset"
10218: relation12.Offset = 0.0
10219: stepName = "relation12.NormalsAligned"
10220: relation12.NormalsAligned = False
10221: stepName = "helpers.CheckJoint"
10222: CheckJoint(relation12, "planar", 0.0, 0.0, False)
10223: stepName = "helpers.CheckFree"
10224: CheckFree(occurrence5, "pin", "Z", "XY")
10225: stepName = "helpers.CheckPlacements"
10226: array224 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 12.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10227: CheckPlacements(doc, array224)
10228: stepName = "helpers.CheckAssembly"
10229: CheckAssembly(doc, 2, 2, 1)
            Case "A26b"
10231: stepName = "helpers.FamilyPartFile"
10232: filename1 = FamilyPartFile(doc, "A26-block", 0.02, 0.03, 0.01, 0.002)
10233: stepName = "helpers.PlaceFamilyMember"
10234: occurrence2 = PlaceFamilyMember(doc, filename1, "Default")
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
10262: array225 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
10263: array226 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
10264: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array225, array226)
10265: stepName = "relation12.FixedOffset"
10266: relation12.FixedOffset = True
10267: stepName = "relation12.Offset"
10268: relation12.Offset = 0.0
10269: stepName = "relation12.NormalsAligned"
10270: relation12.NormalsAligned = False
10271: stepName = "helpers.CheckJoint"
10272: CheckJoint(relation12, "planar", 0.0, 0.0, False)
10273: stepName = "helpers.CheckFree"
10274: CheckFree(occurrence5, "pin", "Z", "XY")
10275: stepName = "helpers.CheckPlacements"
10276: array227 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 0.0, 0.0, 10.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0})
10277: CheckPlacements(doc, array227)
10278: stepName = "helpers.CheckAssembly"
10279: CheckAssembly(doc, 2, 2, 1)
            Case "S08a"
10281: stepName = "helpers.BasePlane"
10282: plane1 = BasePlane(doc, "XZ")
10283: stepName = "doc.ProfileSets.Add"
10284: ps2 = doc.ProfileSets.Add()
10285: stepName = "ps2.Profiles.Add"
10286: profile3 = ps2.Profiles.Add(plane1)
10287: stepName = "profile3.Lines2d.AddBy2Points"
10288: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
10289: stepName = "profile3.Dimensions.Constraint"
10290: profile3.Dimensions.Constraint = False
10291: stepName = "profile3.Dimensions.AddLength"
10292: dimension5 = profile3.Dimensions.AddLength(line4)
10293: stepName = "profile3.Lines2d.AddBy2Points"
10294: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.03, 0), Coordinate(profile3, 0.05, 0.0, 0.03, 1))
10295: stepName = "profile3.Dimensions.Constraint"
10296: profile3.Dimensions.Constraint = False
10297: stepName = "profile3.Dimensions.AddLength"
10298: dimension7 = profile3.Dimensions.AddLength(line6)
10299: stepName = "profile3.Relations2d.AddKeypoint"
10300: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
10301: stepName = "profile3.Relations2d.AddFix"
10302: profile3.Relations2d.AddFix(line4)
10303: stepName = "profile3.End"
10304: validation8 = profile3.[End](12)
10305: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
10306: stepName = "profile3.Visible"
10307: profile3.Visible = False
10308: stepName = "doc.SetGlobalParameter"
10309: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10310: stepName = "doc.SetGlobalParameter"
10311: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10312: stepName = "doc.SetGlobalParameter"
10313: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10314: stepName = "helpers.BodyVolume"
10315: volume9 = BodyVolume(doc)
10316: stepName = "doc.Models.AddBaseContourFlange"
10317: model = InvokeTyped(doc.Models, "Models", "AddBaseContourFlange", New Object() {profile3, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igFinite"), ApiConstant("FeaturePropertyConstants", "igLeft"), 0.04, 0.001, 0.44, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10318: stepName = "helpers.CheckFeature"
10319: CheckFeature(doc, model, volume9, "add", "doc.Models.AddBaseContourFlange", True)
10320: stepName = "doc.Models.Item"
10321: model = doc.Models.Item(1)
10322: stepName = "helpers.CheckContourBase"
10323: CheckContourBase(doc, model, 0.05, 0.03, 0.04, 0.002, 0.001)
            Case "S08b"
10325: stepName = "helpers.BasePlane"
10326: plane1 = BasePlane(doc, "XZ")
10327: stepName = "doc.ProfileSets.Add"
10328: ps2 = doc.ProfileSets.Add()
10329: stepName = "ps2.Profiles.Add"
10330: profile3 = ps2.Profiles.Add(plane1)
10331: stepName = "profile3.Lines2d.AddBy2Points"
10332: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
10333: stepName = "profile3.Dimensions.Constraint"
10334: profile3.Dimensions.Constraint = False
10335: stepName = "profile3.Dimensions.AddLength"
10336: dimension5 = profile3.Dimensions.AddLength(line4)
10337: stepName = "profile3.Lines2d.AddBy2Points"
10338: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.03, 0), Coordinate(profile3, 0.05, 0.0, 0.03, 1))
10339: stepName = "profile3.Dimensions.Constraint"
10340: profile3.Dimensions.Constraint = False
10341: stepName = "profile3.Dimensions.AddLength"
10342: dimension7 = profile3.Dimensions.AddLength(line6)
10343: stepName = "profile3.Relations2d.AddKeypoint"
10344: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
10345: stepName = "profile3.Relations2d.AddFix"
10346: profile3.Relations2d.AddFix(line4)
10347: stepName = "profile3.End"
10348: validation8 = profile3.[End](12)
10349: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
10350: stepName = "profile3.Visible"
10351: profile3.Visible = False
10352: stepName = "doc.SetGlobalParameter"
10353: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10354: stepName = "doc.SetGlobalParameter"
10355: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10356: stepName = "doc.SetGlobalParameter"
10357: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10358: stepName = "helpers.BodyVolume"
10359: volume9 = BodyVolume(doc)
10360: stepName = "doc.Models.AddBaseContourFlange"
10361: model = InvokeTyped(doc.Models, "Models", "AddBaseContourFlange", New Object() {profile3, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igFinite"), ApiConstant("FeaturePropertyConstants", "igLeft"), 0.05, 0.001, 0.44, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10362: stepName = "helpers.CheckFeature"
10363: CheckFeature(doc, model, volume9, "add", "doc.Models.AddBaseContourFlange", True)
10364: stepName = "doc.Models.Item"
10365: model = doc.Models.Item(1)
10366: stepName = "helpers.CheckContourBase"
10367: CheckContourBase(doc, model, 0.05, 0.03, 0.05, 0.002, 0.001)
            Case "S11a"
10369: stepName = "helpers.BasePlane"
10370: plane1 = BasePlane(doc, "XY")
10371: stepName = "doc.ProfileSets.Add"
10372: ps2 = doc.ProfileSets.Add()
10373: stepName = "ps2.Profiles.Add"
10374: profile3 = ps2.Profiles.Add(plane1)
10375: stepName = "profile3.Lines2d.AddBy2Points"
10376: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10377: stepName = "profile3.Lines2d.AddBy2Points"
10378: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10379: stepName = "profile3.Lines2d.AddBy2Points"
10380: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10381: stepName = "profile3.Lines2d.AddBy2Points"
10382: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10383: stepName = "profile3.Relations2d.AddKeypoint"
10384: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10385: stepName = "profile3.Relations2d.AddKeypoint"
10386: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10387: stepName = "profile3.Relations2d.AddKeypoint"
10388: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10389: stepName = "profile3.Relations2d.AddKeypoint"
10390: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10391: stepName = "profile3.Relations2d.AddFix"
10392: profile3.Relations2d.AddFix(line4)
10393: stepName = "profile3.Relations2d.AddFix"
10394: profile3.Relations2d.AddFix(line6)
10395: stepName = "profile3.Dimensions.Constraint"
10396: profile3.Dimensions.Constraint = False
10397: stepName = "profile3.Dimensions.AddLength"
10398: dimension8 = profile3.Dimensions.AddLength(line4)
10399: stepName = "profile3.Dimensions.AddLength"
10400: dimension9 = profile3.Dimensions.AddLength(line5)
10401: stepName = "profile3.End"
10402: validation10 = profile3.[End](12)
10403: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10404: stepName = "profile3.Visible"
10405: profile3.Visible = False
10406: stepName = "doc.SetGlobalParameter"
10407: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10408: stepName = "doc.SetGlobalParameter"
10409: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10410: stepName = "doc.SetGlobalParameter"
10411: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10412: stepName = "helpers.BodyVolume"
10413: volume11 = BodyVolume(doc)
10414: stepName = "doc.Models.AddBaseTab"
10415: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10416: stepName = "helpers.CheckFeature"
10417: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10418: stepName = "helpers.EdgeAt"
10419: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
10420: stepName = "helpers.FlangeDiagnostic"
10421: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
10422: stepName = "helpers.BodyVolume"
10423: volume15 = BodyVolume(doc)
10424: stepName = "model.MultiEdgeFlanges.Add"
10425: array228 = TypedArray("Object", New Object() {edge12})
10426: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array228, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10427: stepName = "helpers.CheckFeature"
10428: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
10429: stepName = "helpers.FaceAt"
10430: face17 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
10431: stepName = "helpers.BendFace"
10432: bend18 = BendFace(model)
10433: stepName = "helpers.BodyVolume"
10434: volume19 = BodyVolume(doc)
10435: stepName = "model.Unbends.Add"
10436: unbend16 = InvokeTyped(model.Unbends, "Unbends", "Add", New Object() {face17, bend18})
10437: stepName = "helpers.CheckFeature"
10438: CheckFeature(doc, unbend16, volume19, "change", "model.Unbends.Add", False)
            Case "S11b"
10440: stepName = "helpers.BasePlane"
10441: plane1 = BasePlane(doc, "XY")
10442: stepName = "doc.ProfileSets.Add"
10443: ps2 = doc.ProfileSets.Add()
10444: stepName = "ps2.Profiles.Add"
10445: profile3 = ps2.Profiles.Add(plane1)
10446: stepName = "profile3.Lines2d.AddBy2Points"
10447: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10448: stepName = "profile3.Lines2d.AddBy2Points"
10449: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10450: stepName = "profile3.Lines2d.AddBy2Points"
10451: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10452: stepName = "profile3.Lines2d.AddBy2Points"
10453: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10454: stepName = "profile3.Relations2d.AddKeypoint"
10455: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10456: stepName = "profile3.Relations2d.AddKeypoint"
10457: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10458: stepName = "profile3.Relations2d.AddKeypoint"
10459: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10460: stepName = "profile3.Relations2d.AddKeypoint"
10461: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10462: stepName = "profile3.Relations2d.AddFix"
10463: profile3.Relations2d.AddFix(line4)
10464: stepName = "profile3.Relations2d.AddFix"
10465: profile3.Relations2d.AddFix(line6)
10466: stepName = "profile3.Dimensions.Constraint"
10467: profile3.Dimensions.Constraint = False
10468: stepName = "profile3.Dimensions.AddLength"
10469: dimension8 = profile3.Dimensions.AddLength(line4)
10470: stepName = "profile3.Dimensions.AddLength"
10471: dimension9 = profile3.Dimensions.AddLength(line5)
10472: stepName = "profile3.End"
10473: validation10 = profile3.[End](12)
10474: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10475: stepName = "profile3.Visible"
10476: profile3.Visible = False
10477: stepName = "doc.SetGlobalParameter"
10478: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10479: stepName = "doc.SetGlobalParameter"
10480: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10481: stepName = "doc.SetGlobalParameter"
10482: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10483: stepName = "helpers.BodyVolume"
10484: volume11 = BodyVolume(doc)
10485: stepName = "doc.Models.AddBaseTab"
10486: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10487: stepName = "helpers.CheckFeature"
10488: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10489: stepName = "helpers.EdgeAt"
10490: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
10491: stepName = "helpers.FlangeDiagnostic"
10492: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
10493: stepName = "helpers.BodyVolume"
10494: volume15 = BodyVolume(doc)
10495: stepName = "model.MultiEdgeFlanges.Add"
10496: array229 = TypedArray("Object", New Object() {edge12})
10497: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array229, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10498: stepName = "helpers.CheckFeature"
10499: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
10500: stepName = "helpers.FaceAt"
10501: face17 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
10502: stepName = "helpers.BendFace"
10503: bend18 = BendFace(model)
10504: stepName = "helpers.BodyVolume"
10505: volume19 = BodyVolume(doc)
10506: stepName = "model.Unbends.Add"
10507: unbend16 = InvokeTyped(model.Unbends, "Unbends", "Add", New Object() {face17, bend18})
10508: stepName = "helpers.CheckFeature"
10509: CheckFeature(doc, unbend16, volume19, "change", "model.Unbends.Add", False)
10510: stepName = "helpers.FlatBendFace"
10511: bend21 = FlatBendFace(model, 0.002)
10512: stepName = "helpers.BodyVolume"
10513: volume22 = BodyVolume(doc)
10514: stepName = "model.Rebends.Add"
10515: rebend20 = InvokeTyped(model.Rebends, "Rebends", "Add", New Object() {bend21})
10516: stepName = "helpers.CheckFeature"
10517: CheckFeature(doc, rebend20, volume22, "change", "model.Rebends.Add", False)
            Case "S12a"
10519: stepName = "helpers.BasePlane"
10520: plane1 = BasePlane(doc, "XY")
10521: stepName = "doc.ProfileSets.Add"
10522: ps2 = doc.ProfileSets.Add()
10523: stepName = "ps2.Profiles.Add"
10524: profile3 = ps2.Profiles.Add(plane1)
10525: stepName = "profile3.Lines2d.AddBy2Points"
10526: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10527: stepName = "profile3.Lines2d.AddBy2Points"
10528: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10529: stepName = "profile3.Lines2d.AddBy2Points"
10530: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10531: stepName = "profile3.Lines2d.AddBy2Points"
10532: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10533: stepName = "profile3.Relations2d.AddKeypoint"
10534: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10535: stepName = "profile3.Relations2d.AddKeypoint"
10536: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10537: stepName = "profile3.Relations2d.AddKeypoint"
10538: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10539: stepName = "profile3.Relations2d.AddKeypoint"
10540: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10541: stepName = "profile3.Relations2d.AddFix"
10542: profile3.Relations2d.AddFix(line4)
10543: stepName = "profile3.Relations2d.AddFix"
10544: profile3.Relations2d.AddFix(line6)
10545: stepName = "profile3.Dimensions.Constraint"
10546: profile3.Dimensions.Constraint = False
10547: stepName = "profile3.Dimensions.AddLength"
10548: dimension8 = profile3.Dimensions.AddLength(line4)
10549: stepName = "profile3.Dimensions.AddLength"
10550: dimension9 = profile3.Dimensions.AddLength(line5)
10551: stepName = "profile3.End"
10552: validation10 = profile3.[End](12)
10553: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10554: stepName = "profile3.Visible"
10555: profile3.Visible = False
10556: stepName = "doc.SetGlobalParameter"
10557: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10558: stepName = "doc.SetGlobalParameter"
10559: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10560: stepName = "doc.SetGlobalParameter"
10561: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10562: stepName = "helpers.BodyVolume"
10563: volume11 = BodyVolume(doc)
10564: stepName = "doc.Models.AddBaseTab"
10565: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10566: stepName = "helpers.CheckFeature"
10567: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10568: stepName = "helpers.EdgeAt"
10569: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
10570: stepName = "helpers.FlangeDiagnostic"
10571: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
10572: stepName = "helpers.BodyVolume"
10573: volume15 = BodyVolume(doc)
10574: stepName = "model.MultiEdgeFlanges.Add"
10575: array230 = TypedArray("Object", New Object() {edge12})
10576: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array230, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10577: stepName = "helpers.CheckFeature"
10578: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
10579: stepName = "helpers.FaceAt"
10580: face17 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
10581: stepName = "helpers.BendFace"
10582: bend18 = BendFace(model)
10583: stepName = "helpers.BodyVolume"
10584: volume19 = BodyVolume(doc)
10585: stepName = "model.Unbends.Add"
10586: unbend16 = InvokeTyped(model.Unbends, "Unbends", "Add", New Object() {face17, bend18})
10587: stepName = "helpers.CheckFeature"
10588: CheckFeature(doc, unbend16, volume19, "change", "model.Unbends.Add", False)
10589: stepName = "helpers.FaceAt"
10590: face20 = FaceAt(model, 0.05, 0.055, 0.002, 0, 0, 1)
10591: stepName = "doc.RefPlanes.AddParallelByDistance"
10592: plane21 = doc.RefPlanes.AddParallelByDistance(face20, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
10593: stepName = "doc.ProfileSets.Add"
10594: ps22 = doc.ProfileSets.Add()
10595: stepName = "ps22.Profiles.Add"
10596: profile23 = ps22.Profiles.Add(plane21)
10597: stepName = "profile23.Lines2d.AddBy2Points"
10598: line24 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.04, 0.05, 0.002, 0), Coordinate(profile23, 0.04, 0.05, 0.002, 1), Coordinate(profile23, 0.06, 0.05, 0.002, 0), Coordinate(profile23, 0.06, 0.05, 0.002, 1))
10599: stepName = "profile23.Lines2d.AddBy2Points"
10600: line25 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.06, 0.05, 0.002, 0), Coordinate(profile23, 0.06, 0.05, 0.002, 1), Coordinate(profile23, 0.06, 0.066, 0.002, 0), Coordinate(profile23, 0.06, 0.066, 0.002, 1))
10601: stepName = "profile23.Lines2d.AddBy2Points"
10602: line26 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.06, 0.066, 0.002, 0), Coordinate(profile23, 0.06, 0.066, 0.002, 1), Coordinate(profile23, 0.04, 0.066, 0.002, 0), Coordinate(profile23, 0.04, 0.066, 0.002, 1))
10603: stepName = "profile23.Lines2d.AddBy2Points"
10604: line27 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.04, 0.066, 0.002, 0), Coordinate(profile23, 0.04, 0.066, 0.002, 1), Coordinate(profile23, 0.04, 0.05, 0.002, 0), Coordinate(profile23, 0.04, 0.05, 0.002, 1))
10605: stepName = "profile23.Relations2d.AddKeypoint"
10606: profile23.Relations2d.AddKeypoint(line24, 1, line25, 0)
10607: stepName = "profile23.Relations2d.AddKeypoint"
10608: profile23.Relations2d.AddKeypoint(line25, 1, line26, 0)
10609: stepName = "profile23.Relations2d.AddKeypoint"
10610: profile23.Relations2d.AddKeypoint(line26, 1, line27, 0)
10611: stepName = "profile23.Relations2d.AddKeypoint"
10612: profile23.Relations2d.AddKeypoint(line27, 1, line24, 0)
10613: stepName = "profile23.Relations2d.AddFix"
10614: profile23.Relations2d.AddFix(line24)
10615: stepName = "profile23.Relations2d.AddFix"
10616: profile23.Relations2d.AddFix(line26)
10617: stepName = "profile23.Dimensions.Constraint"
10618: profile23.Dimensions.Constraint = False
10619: stepName = "profile23.Dimensions.AddLength"
10620: dimension28 = profile23.Dimensions.AddLength(line24)
10621: stepName = "profile23.Dimensions.AddLength"
10622: dimension29 = profile23.Dimensions.AddLength(line25)
10623: stepName = "profile23.End"
10624: validation30 = profile23.[End](12)
10625: If CInt(validation30) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation30))
10626: stepName = "profile23.Visible"
10627: profile23.Visible = False
10628: stepName = "helpers.BodyVolume"
10629: volume32 = BodyVolume(doc)
10630: stepName = "model.ExtrudedCutouts.AddThroughAll"
10631: feature31 = model.ExtrudedCutouts.AddThroughAll(profile23, 1, PlaneSide(plane21, 2, 1))
10632: stepName = "helpers.CheckFeature"
10633: CheckFeature(doc, feature31, volume32, "change", "model.ExtrudedCutouts.AddThroughAll", False)
10634: stepName = "helpers.FlatBendFace"
10635: bend34 = FlatBendFace(model, 0.002)
10636: stepName = "helpers.BodyVolume"
10637: volume35 = BodyVolume(doc)
10638: stepName = "model.Rebends.Add"
10639: rebend33 = InvokeTyped(model.Rebends, "Rebends", "Add", New Object() {bend34})
10640: stepName = "helpers.CheckFeature"
10641: CheckFeature(doc, rebend33, volume35, "change", "model.Rebends.Add", False)
            Case "S14a"
10643: stepName = "helpers.BasePlane"
10644: plane1 = BasePlane(doc, "XY")
10645: stepName = "doc.ProfileSets.Add"
10646: ps2 = doc.ProfileSets.Add()
10647: stepName = "ps2.Profiles.Add"
10648: profile3 = ps2.Profiles.Add(plane1)
10649: stepName = "profile3.Lines2d.AddBy2Points"
10650: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10651: stepName = "profile3.Lines2d.AddBy2Points"
10652: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10653: stepName = "profile3.Lines2d.AddBy2Points"
10654: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10655: stepName = "profile3.Lines2d.AddBy2Points"
10656: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10657: stepName = "profile3.Relations2d.AddKeypoint"
10658: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10659: stepName = "profile3.Relations2d.AddKeypoint"
10660: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10661: stepName = "profile3.Relations2d.AddKeypoint"
10662: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10663: stepName = "profile3.Relations2d.AddKeypoint"
10664: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10665: stepName = "profile3.Relations2d.AddFix"
10666: profile3.Relations2d.AddFix(line4)
10667: stepName = "profile3.Relations2d.AddFix"
10668: profile3.Relations2d.AddFix(line6)
10669: stepName = "profile3.Dimensions.Constraint"
10670: profile3.Dimensions.Constraint = False
10671: stepName = "profile3.Dimensions.AddLength"
10672: dimension8 = profile3.Dimensions.AddLength(line4)
10673: stepName = "profile3.Dimensions.AddLength"
10674: dimension9 = profile3.Dimensions.AddLength(line5)
10675: stepName = "profile3.End"
10676: validation10 = profile3.[End](12)
10677: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10678: stepName = "profile3.Visible"
10679: profile3.Visible = False
10680: stepName = "doc.SetGlobalParameter"
10681: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10682: stepName = "doc.SetGlobalParameter"
10683: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10684: stepName = "doc.SetGlobalParameter"
10685: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10686: stepName = "helpers.BodyVolume"
10687: volume11 = BodyVolume(doc)
10688: stepName = "doc.Models.AddBaseTab"
10689: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10690: stepName = "helpers.CheckFeature"
10691: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10692: stepName = "helpers.EdgeAt"
10693: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
10694: stepName = "helpers.FlangeDiagnostic"
10695: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
10696: stepName = "helpers.BodyVolume"
10697: volume15 = BodyVolume(doc)
10698: stepName = "model.MultiEdgeFlanges.Add"
10699: array231 = TypedArray("Object", New Object() {edge12})
10700: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array231, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
10701: stepName = "helpers.CheckFeature"
10702: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
10703: stepName = "helpers.BasePlane"
10704: plane16 = BasePlane(doc, "XZ")
10705: stepName = "doc.RefPlanes.AddParallelByDistance"
10706: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 1, 2))
10707: stepName = "helpers.BasePlane"
10708: plane18 = BasePlane(doc, "XZ")
10709: stepName = "doc.RefPlanes.AddParallelByDistance"
10710: plane19 = doc.RefPlanes.AddParallelByDistance(plane18, 0.03, PlaneSide(plane18, 1, 2))
10711: stepName = "helpers.BodyVolume"
10712: volume21 = BodyVolume(doc)
10713: stepName = "model.MirrorCopies.Add"
10714: array232 = TypedArray("MultiEdgeFlange", New Object() {flange14})
10715: mirror20 = model.MirrorCopies.Add(plane19, 1, array232)
10716: stepName = "helpers.CheckFeature"
10717: CheckFeature(doc, mirror20, volume21, "change", "model.MirrorCopies.Add", False)
            Case "S15a"
10719: stepName = "helpers.BasePlane"
10720: plane1 = BasePlane(doc, "XY")
10721: stepName = "doc.ProfileSets.Add"
10722: ps2 = doc.ProfileSets.Add()
10723: stepName = "ps2.Profiles.Add"
10724: profile3 = ps2.Profiles.Add(plane1)
10725: stepName = "profile3.Lines2d.AddBy2Points"
10726: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10727: stepName = "profile3.Lines2d.AddBy2Points"
10728: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10729: stepName = "profile3.Lines2d.AddBy2Points"
10730: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10731: stepName = "profile3.Lines2d.AddBy2Points"
10732: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10733: stepName = "profile3.Relations2d.AddKeypoint"
10734: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10735: stepName = "profile3.Relations2d.AddKeypoint"
10736: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10737: stepName = "profile3.Relations2d.AddKeypoint"
10738: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10739: stepName = "profile3.Relations2d.AddKeypoint"
10740: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10741: stepName = "profile3.Relations2d.AddFix"
10742: profile3.Relations2d.AddFix(line4)
10743: stepName = "profile3.Relations2d.AddFix"
10744: profile3.Relations2d.AddFix(line6)
10745: stepName = "profile3.Dimensions.Constraint"
10746: profile3.Dimensions.Constraint = False
10747: stepName = "profile3.Dimensions.AddLength"
10748: dimension8 = profile3.Dimensions.AddLength(line4)
10749: stepName = "profile3.Dimensions.AddLength"
10750: dimension9 = profile3.Dimensions.AddLength(line5)
10751: stepName = "profile3.End"
10752: validation10 = profile3.[End](12)
10753: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10754: stepName = "profile3.Visible"
10755: profile3.Visible = False
10756: stepName = "doc.SetGlobalParameter"
10757: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10758: stepName = "doc.SetGlobalParameter"
10759: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10760: stepName = "doc.SetGlobalParameter"
10761: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10762: stepName = "helpers.BodyVolume"
10763: volume11 = BodyVolume(doc)
10764: stepName = "doc.Models.AddBaseTab"
10765: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10766: stepName = "helpers.CheckFeature"
10767: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10768: stepName = "helpers.EdgeAt"
10769: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
10770: stepName = "helpers.EdgeAt"
10771: edge13 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
10772: stepName = "helpers.BodyVolume"
10773: volume15 = BodyVolume(doc)
10774: stepName = "model.Rounds.Add"
10775: array233 = TypedArray("Edge", New Object() {edge12, edge13})
10776: array234 = TypedArray("Double", New Object() {0.003, 0.003})
10777: round14 = model.Rounds.Add(2, array233, array234)
10778: stepName = "helpers.CheckFeature"
10779: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "S15b"
10781: stepName = "helpers.BasePlane"
10782: plane1 = BasePlane(doc, "XY")
10783: stepName = "doc.ProfileSets.Add"
10784: ps2 = doc.ProfileSets.Add()
10785: stepName = "ps2.Profiles.Add"
10786: profile3 = ps2.Profiles.Add(plane1)
10787: stepName = "profile3.Lines2d.AddBy2Points"
10788: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10789: stepName = "profile3.Lines2d.AddBy2Points"
10790: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10791: stepName = "profile3.Lines2d.AddBy2Points"
10792: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10793: stepName = "profile3.Lines2d.AddBy2Points"
10794: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10795: stepName = "profile3.Relations2d.AddKeypoint"
10796: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10797: stepName = "profile3.Relations2d.AddKeypoint"
10798: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10799: stepName = "profile3.Relations2d.AddKeypoint"
10800: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10801: stepName = "profile3.Relations2d.AddKeypoint"
10802: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10803: stepName = "profile3.Relations2d.AddFix"
10804: profile3.Relations2d.AddFix(line4)
10805: stepName = "profile3.Relations2d.AddFix"
10806: profile3.Relations2d.AddFix(line6)
10807: stepName = "profile3.Dimensions.Constraint"
10808: profile3.Dimensions.Constraint = False
10809: stepName = "profile3.Dimensions.AddLength"
10810: dimension8 = profile3.Dimensions.AddLength(line4)
10811: stepName = "profile3.Dimensions.AddLength"
10812: dimension9 = profile3.Dimensions.AddLength(line5)
10813: stepName = "profile3.End"
10814: validation10 = profile3.[End](12)
10815: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10816: stepName = "profile3.Visible"
10817: profile3.Visible = False
10818: stepName = "doc.SetGlobalParameter"
10819: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
10820: stepName = "doc.SetGlobalParameter"
10821: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
10822: stepName = "doc.SetGlobalParameter"
10823: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
10824: stepName = "helpers.BodyVolume"
10825: volume11 = BodyVolume(doc)
10826: stepName = "doc.Models.AddBaseTab"
10827: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
10828: stepName = "helpers.CheckFeature"
10829: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
10830: stepName = "helpers.EdgeAt"
10831: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
10832: stepName = "helpers.EdgeAt"
10833: edge13 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
10834: stepName = "helpers.BodyVolume"
10835: volume15 = BodyVolume(doc)
10836: stepName = "model.Rounds.Add"
10837: array235 = TypedArray("Edge", New Object() {edge12, edge13})
10838: array236 = TypedArray("Double", New Object() {0.003, 0.003})
10839: round14 = model.Rounds.Add(2, array235, array236)
10840: stepName = "helpers.CheckFeature"
10841: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
10842: stepName = "helpers.FaceAt"
10843: face16 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
10844: stepName = "doc.RefPlanes.AddParallelByDistance"
10845: plane17 = doc.RefPlanes.AddParallelByDistance(face16, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
10846: stepName = "doc.ProfileSets.Add"
10847: ps18 = doc.ProfileSets.Add()
10848: stepName = "ps18.Profiles.Add"
10849: profile19 = ps18.Profiles.Add(plane17)
10850: stepName = "profile19.Lines2d.AddBy2Points"
10851: line20 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, -0.005, 0.05, 0.002, 0), Coordinate(profile19, -0.005, 0.05, 0.002, 1), Coordinate(profile19, 0.01, 0.05, 0.002, 0), Coordinate(profile19, 0.01, 0.05, 0.002, 1))
10852: stepName = "profile19.Lines2d.AddBy2Points"
10853: line21 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, 0.01, 0.05, 0.002, 0), Coordinate(profile19, 0.01, 0.05, 0.002, 1), Coordinate(profile19, 0.01, 0.065, 0.002, 0), Coordinate(profile19, 0.01, 0.065, 0.002, 1))
10854: stepName = "profile19.Lines2d.AddBy2Points"
10855: line22 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, 0.01, 0.065, 0.002, 0), Coordinate(profile19, 0.01, 0.065, 0.002, 1), Coordinate(profile19, -0.005, 0.065, 0.002, 0), Coordinate(profile19, -0.005, 0.065, 0.002, 1))
10856: stepName = "profile19.Lines2d.AddBy2Points"
10857: line23 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, -0.005, 0.065, 0.002, 0), Coordinate(profile19, -0.005, 0.065, 0.002, 1), Coordinate(profile19, -0.005, 0.05, 0.002, 0), Coordinate(profile19, -0.005, 0.05, 0.002, 1))
10858: stepName = "profile19.Relations2d.AddKeypoint"
10859: profile19.Relations2d.AddKeypoint(line20, 1, line21, 0)
10860: stepName = "profile19.Relations2d.AddKeypoint"
10861: profile19.Relations2d.AddKeypoint(line21, 1, line22, 0)
10862: stepName = "profile19.Relations2d.AddKeypoint"
10863: profile19.Relations2d.AddKeypoint(line22, 1, line23, 0)
10864: stepName = "profile19.Relations2d.AddKeypoint"
10865: profile19.Relations2d.AddKeypoint(line23, 1, line20, 0)
10866: stepName = "profile19.Relations2d.AddFix"
10867: profile19.Relations2d.AddFix(line20)
10868: stepName = "profile19.Relations2d.AddFix"
10869: profile19.Relations2d.AddFix(line22)
10870: stepName = "profile19.Dimensions.Constraint"
10871: profile19.Dimensions.Constraint = False
10872: stepName = "profile19.Dimensions.AddLength"
10873: dimension24 = profile19.Dimensions.AddLength(line20)
10874: stepName = "profile19.Dimensions.AddLength"
10875: dimension25 = profile19.Dimensions.AddLength(line21)
10876: stepName = "profile19.End"
10877: validation26 = profile19.[End](12)
10878: If CInt(validation26) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation26))
10879: stepName = "profile19.Visible"
10880: profile19.Visible = False
10881: stepName = "helpers.BodyVolume"
10882: volume28 = BodyVolume(doc)
10883: stepName = "model.ExtrudedCutouts.AddThroughAll"
10884: feature27 = model.ExtrudedCutouts.AddThroughAll(profile19, 1, PlaneSide(plane17, 2, 1))
10885: stepName = "helpers.CheckFeature"
10886: CheckFeature(doc, feature27, volume28, "change", "model.ExtrudedCutouts.AddThroughAll", False)
            Case "X01a"
10888: stepName = "helpers.BasePlane"
10889: plane1 = BasePlane(doc, "XY")
10890: stepName = "doc.ProfileSets.Add"
10891: ps2 = doc.ProfileSets.Add()
10892: stepName = "ps2.Profiles.Add"
10893: profile3 = ps2.Profiles.Add(plane1)
10894: stepName = "profile3.Lines2d.AddBy2Points"
10895: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
10896: stepName = "profile3.Lines2d.AddBy2Points"
10897: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
10898: stepName = "profile3.Lines2d.AddBy2Points"
10899: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1))
10900: stepName = "profile3.Lines2d.AddBy2Points"
10901: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10902: stepName = "profile3.Relations2d.AddKeypoint"
10903: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10904: stepName = "profile3.Relations2d.AddKeypoint"
10905: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10906: stepName = "profile3.Relations2d.AddKeypoint"
10907: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10908: stepName = "profile3.Relations2d.AddKeypoint"
10909: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10910: stepName = "profile3.Relations2d.AddFix"
10911: profile3.Relations2d.AddFix(line4)
10912: stepName = "profile3.Relations2d.AddFix"
10913: profile3.Relations2d.AddFix(line6)
10914: stepName = "profile3.Dimensions.Constraint"
10915: profile3.Dimensions.Constraint = False
10916: stepName = "profile3.Dimensions.AddLength"
10917: dimension8 = profile3.Dimensions.AddLength(line4)
10918: stepName = "profile3.Dimensions.AddLength"
10919: dimension9 = profile3.Dimensions.AddLength(line5)
10920: stepName = "profile3.Lines2d.AddBy2Points"
10921: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
10922: stepName = "profile3.Lines2d.AddBy2Points"
10923: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
10924: stepName = "profile3.Lines2d.AddBy2Points"
10925: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
10926: stepName = "profile3.Lines2d.AddBy2Points"
10927: line13 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
10928: stepName = "profile3.Relations2d.AddKeypoint"
10929: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
10930: stepName = "profile3.Relations2d.AddKeypoint"
10931: profile3.Relations2d.AddKeypoint(line11, 1, line12, 0)
10932: stepName = "profile3.Relations2d.AddKeypoint"
10933: profile3.Relations2d.AddKeypoint(line12, 1, line13, 0)
10934: stepName = "profile3.Relations2d.AddKeypoint"
10935: profile3.Relations2d.AddKeypoint(line13, 1, line10, 0)
10936: stepName = "profile3.Relations2d.AddFix"
10937: profile3.Relations2d.AddFix(line10)
10938: stepName = "profile3.Relations2d.AddFix"
10939: profile3.Relations2d.AddFix(line12)
10940: stepName = "profile3.Dimensions.Constraint"
10941: profile3.Dimensions.Constraint = False
10942: stepName = "profile3.Dimensions.AddLength"
10943: dimension14 = profile3.Dimensions.AddLength(line10)
10944: stepName = "profile3.Dimensions.AddLength"
10945: dimension15 = profile3.Dimensions.AddLength(line11)
10946: stepName = "profile3.End"
10947: validation16 = profile3.[End](1)
10948: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
10949: stepName = "profile3.Visible"
10950: profile3.Visible = False
10951: stepName = "helpers.BodyVolume"
10952: volume17 = BodyVolume(doc)
10953: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10954: array237 = TypedArray("Profile", New Object() {profile3})
10955: model = doc.Models.AddFiniteExtrudedProtrusion(1, array237, PlaneSide(plane1, 2, 2), 0.005)
10956: stepName = "helpers.CheckFeature"
10957: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10958: stepName = "model.ExtrudedProtrusions.Item"
10959: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "X01b"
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
11027: array238 = TypedArray("Profile", New Object() {profile3})
11028: model = doc.Models.AddFiniteExtrudedProtrusion(1, array238, PlaneSide(plane1, 2, 2), 0.005)
11029: stepName = "helpers.CheckFeature"
11030: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11031: stepName = "model.ExtrudedProtrusions.Item"
11032: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "X01c"
11034: stepName = "helpers.BasePlane"
11035: plane1 = BasePlane(doc, "XY")
11036: stepName = "doc.ProfileSets.Add"
11037: ps2 = doc.ProfileSets.Add()
11038: stepName = "ps2.Profiles.Add"
11039: profile3 = ps2.Profiles.Add(plane1)
11040: stepName = "profile3.Lines2d.AddBy2Points"
11041: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
11042: stepName = "profile3.Lines2d.AddBy2Points"
11043: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
11044: stepName = "profile3.Lines2d.AddBy2Points"
11045: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
11046: stepName = "profile3.Lines2d.AddBy2Points"
11047: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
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
11060: stepName = "profile3.End"
11061: validation8 = profile3.[End](1)
11062: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11063: stepName = "profile3.Visible"
11064: profile3.Visible = False
11065: stepName = "helpers.BodyVolume"
11066: volume9 = BodyVolume(doc)
11067: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11068: array239 = TypedArray("Profile", New Object() {profile3})
11069: model = doc.Models.AddFiniteExtrudedProtrusion(1, array239, PlaneSide(plane1, 2, 2), 0.005)
11070: stepName = "helpers.CheckFeature"
11071: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11072: stepName = "model.ExtrudedProtrusions.Item"
11073: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X02a"
11075: stepName = "helpers.BasePlane"
11076: plane1 = BasePlane(doc, "XY")
11077: stepName = "doc.ProfileSets.Add"
11078: ps2 = doc.ProfileSets.Add()
11079: stepName = "ps2.Profiles.Add"
11080: profile3 = ps2.Profiles.Add(plane1)
11081: stepName = "profile3.Lines2d.AddBy2Points"
11082: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1))
11083: stepName = "profile3.Lines2d.AddBy2Points"
11084: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1))
11085: stepName = "profile3.Lines2d.AddBy2Points"
11086: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1))
11087: stepName = "profile3.Lines2d.AddBy2Points"
11088: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1))
11089: stepName = "profile3.Relations2d.AddKeypoint"
11090: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11091: stepName = "profile3.Relations2d.AddKeypoint"
11092: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11093: stepName = "profile3.Relations2d.AddKeypoint"
11094: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11095: stepName = "profile3.Relations2d.AddKeypoint"
11096: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11097: stepName = "profile3.Relations2d.AddFix"
11098: profile3.Relations2d.AddFix(line4)
11099: stepName = "profile3.Relations2d.AddFix"
11100: profile3.Relations2d.AddFix(line6)
11101: stepName = "profile3.Dimensions.Constraint"
11102: profile3.Dimensions.Constraint = False
11103: stepName = "profile3.Dimensions.AddLength"
11104: dimension8 = profile3.Dimensions.AddLength(line4)
11105: stepName = "profile3.Dimensions.AddLength"
11106: dimension9 = profile3.Dimensions.AddLength(line5)
11107: stepName = "profile3.Circles2d.AddByCenterRadius"
11108: circle10 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.005)
11109: stepName = "profile3.Relations2d.AddFix"
11110: profile3.Relations2d.AddFix(circle10)
11111: stepName = "profile3.Dimensions.Constraint"
11112: profile3.Dimensions.Constraint = False
11113: stepName = "profile3.Dimensions.AddCircularDiameter"
11114: dimension11 = profile3.Dimensions.AddCircularDiameter(circle10)
11115: stepName = "profile3.End"
11116: validation12 = profile3.[End](8193)
11117: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
11118: stepName = "profile3.Visible"
11119: profile3.Visible = False
11120: stepName = "helpers.BodyVolume"
11121: volume13 = BodyVolume(doc)
11122: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11123: array240 = TypedArray("Profile", New Object() {profile3})
11124: model = doc.Models.AddFiniteExtrudedProtrusion(1, array240, PlaneSide(plane1, 2, 2), 0.005)
11125: stepName = "helpers.CheckFeature"
11126: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11127: stepName = "model.ExtrudedProtrusions.Item"
11128: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X02b"
11130: stepName = "helpers.BasePlane"
11131: plane1 = BasePlane(doc, "XY")
11132: stepName = "doc.ProfileSets.Add"
11133: ps2 = doc.ProfileSets.Add()
11134: stepName = "ps2.Profiles.Add"
11135: profile3 = ps2.Profiles.Add(plane1)
11136: stepName = "profile3.Circles2d.AddByCenterRadius"
11137: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.005)
11138: stepName = "profile3.Relations2d.AddFix"
11139: profile3.Relations2d.AddFix(circle4)
11140: stepName = "profile3.End"
11141: validation5 = profile3.[End](1)
11142: If CInt(validation5) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation5))
11143: stepName = "profile3.Visible"
11144: profile3.Visible = False
11145: stepName = "helpers.BodyVolume"
11146: volume6 = BodyVolume(doc)
11147: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11148: array241 = TypedArray("Profile", New Object() {profile3})
11149: model = doc.Models.AddFiniteExtrudedProtrusion(1, array241, PlaneSide(plane1, 2, 2), 0.005)
11150: stepName = "helpers.CheckFeature"
11151: CheckFeature(doc, model, volume6, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11152: stepName = "model.ExtrudedProtrusions.Item"
11153: feature7 = model.ExtrudedProtrusions.Item(1)
            Case "X02c"
11155: stepName = "helpers.BasePlane"
11156: plane1 = BasePlane(doc, "XY")
11157: stepName = "doc.ProfileSets.Add"
11158: ps2 = doc.ProfileSets.Add()
11159: stepName = "ps2.Profiles.Add"
11160: profile3 = ps2.Profiles.Add(plane1)
11161: stepName = "profile3.Lines2d.AddBy2Points"
11162: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1))
11163: stepName = "profile3.Lines2d.AddBy2Points"
11164: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1))
11165: stepName = "profile3.Lines2d.AddBy2Points"
11166: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1))
11167: stepName = "profile3.Lines2d.AddBy2Points"
11168: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1))
11169: stepName = "profile3.Relations2d.AddKeypoint"
11170: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11171: stepName = "profile3.Relations2d.AddKeypoint"
11172: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11173: stepName = "profile3.Relations2d.AddKeypoint"
11174: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11175: stepName = "profile3.Relations2d.AddKeypoint"
11176: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11177: stepName = "profile3.Relations2d.AddFix"
11178: profile3.Relations2d.AddFix(line4)
11179: stepName = "profile3.Relations2d.AddFix"
11180: profile3.Relations2d.AddFix(line6)
11181: stepName = "profile3.End"
11182: validation8 = profile3.[End](1)
11183: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11184: stepName = "profile3.Visible"
11185: profile3.Visible = False
11186: stepName = "helpers.BodyVolume"
11187: volume9 = BodyVolume(doc)
11188: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11189: array242 = TypedArray("Profile", New Object() {profile3})
11190: model = doc.Models.AddFiniteExtrudedProtrusion(1, array242, PlaneSide(plane1, 2, 2), 0.005)
11191: stepName = "helpers.CheckFeature"
11192: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11193: stepName = "model.ExtrudedProtrusions.Item"
11194: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X03a"
11196: stepName = "helpers.BasePlane"
11197: plane1 = BasePlane(doc, "XY")
11198: stepName = "doc.ProfileSets.Add"
11199: ps2 = doc.ProfileSets.Add()
11200: stepName = "ps2.Profiles.Add"
11201: profile3 = ps2.Profiles.Add(plane1)
11202: stepName = "profile3.Lines2d.AddBy2Points"
11203: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
11204: stepName = "profile3.Lines2d.AddBy2Points"
11205: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
11206: stepName = "profile3.Lines2d.AddBy2Points"
11207: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
11208: stepName = "profile3.Lines2d.AddBy2Points"
11209: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
11210: stepName = "profile3.Relations2d.AddKeypoint"
11211: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11212: stepName = "profile3.Relations2d.AddKeypoint"
11213: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11214: stepName = "profile3.Relations2d.AddKeypoint"
11215: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11216: stepName = "profile3.Relations2d.AddKeypoint"
11217: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11218: stepName = "profile3.Relations2d.AddFix"
11219: profile3.Relations2d.AddFix(line4)
11220: stepName = "profile3.Relations2d.AddFix"
11221: profile3.Relations2d.AddFix(line6)
11222: stepName = "profile3.End"
11223: validation8 = profile3.[End](1)
11224: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11225: stepName = "profile3.Visible"
11226: profile3.Visible = False
11227: stepName = "helpers.BodyVolume"
11228: volume9 = BodyVolume(doc)
11229: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11230: array243 = TypedArray("Profile", New Object() {profile3})
11231: model = doc.Models.AddFiniteExtrudedProtrusion(1, array243, PlaneSide(plane1, 2, 2), 0.005)
11232: stepName = "helpers.CheckFeature"
11233: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11234: stepName = "model.ExtrudedProtrusions.Item"
11235: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X03b"
11237: stepName = "helpers.BasePlane"
11238: plane1 = BasePlane(doc, "XY")
11239: stepName = "doc.ProfileSets.Add"
11240: ps2 = doc.ProfileSets.Add()
11241: stepName = "ps2.Profiles.Add"
11242: profile3 = ps2.Profiles.Add(plane1)
11243: stepName = "profile3.Lines2d.AddBy2Points"
11244: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11245: stepName = "profile3.Lines2d.AddBy2Points"
11246: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
11247: stepName = "profile3.Lines2d.AddBy2Points"
11248: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
11249: stepName = "profile3.Lines2d.AddBy2Points"
11250: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
11251: stepName = "profile3.Relations2d.AddKeypoint"
11252: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11253: stepName = "profile3.Relations2d.AddKeypoint"
11254: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11255: stepName = "profile3.Relations2d.AddKeypoint"
11256: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11257: stepName = "profile3.Relations2d.AddKeypoint"
11258: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11259: stepName = "profile3.Relations2d.AddFix"
11260: profile3.Relations2d.AddFix(line4)
11261: stepName = "profile3.Relations2d.AddFix"
11262: profile3.Relations2d.AddFix(line6)
11263: stepName = "profile3.End"
11264: validation8 = profile3.[End](1)
11265: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11266: stepName = "profile3.Visible"
11267: profile3.Visible = False
11268: stepName = "helpers.BodyVolume"
11269: volume9 = BodyVolume(doc)
11270: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11271: array244 = TypedArray("Profile", New Object() {profile3})
11272: model = doc.Models.AddFiniteExtrudedProtrusion(1, array244, PlaneSide(plane1, 2, 2), 0.005)
11273: stepName = "helpers.CheckFeature"
11274: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11275: stepName = "model.ExtrudedProtrusions.Item"
11276: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X03c"
11278: stepName = "helpers.BasePlane"
11279: plane1 = BasePlane(doc, "XY")
11280: stepName = "doc.ProfileSets.Add"
11281: ps2 = doc.ProfileSets.Add()
11282: stepName = "ps2.Profiles.Add"
11283: profile3 = ps2.Profiles.Add(plane1)
11284: stepName = "profile3.Lines2d.AddBy2Points"
11285: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
11286: stepName = "profile3.Lines2d.AddBy2Points"
11287: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11288: stepName = "profile3.Lines2d.AddBy2Points"
11289: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
11290: stepName = "profile3.Lines2d.AddBy2Points"
11291: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
11292: stepName = "profile3.Lines2d.AddBy2Points"
11293: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
11294: stepName = "profile3.Lines2d.AddBy2Points"
11295: line9 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.05, 0.03, 0.0, 0), Coordinate(profile3, 0.05, 0.03, 0.0, 1))
11296: stepName = "profile3.Lines2d.AddBy2Points"
11297: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.03, 0.0, 0), Coordinate(profile3, 0.05, 0.03, 0.0, 1), Coordinate(profile3, 0.02, 0.03, 0.0, 0), Coordinate(profile3, 0.02, 0.03, 0.0, 1))
11298: stepName = "profile3.Lines2d.AddBy2Points"
11299: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.03, 0.0, 0), Coordinate(profile3, 0.02, 0.03, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
11300: stepName = "profile3.Relations2d.AddKeypoint"
11301: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11302: stepName = "profile3.Relations2d.AddKeypoint"
11303: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11304: stepName = "profile3.Relations2d.AddKeypoint"
11305: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11306: stepName = "profile3.Relations2d.AddKeypoint"
11307: profile3.Relations2d.AddKeypoint(line7, 1, line8, 0)
11308: stepName = "profile3.Relations2d.AddKeypoint"
11309: profile3.Relations2d.AddKeypoint(line8, 1, line9, 0)
11310: stepName = "profile3.Relations2d.AddKeypoint"
11311: profile3.Relations2d.AddKeypoint(line9, 1, line10, 0)
11312: stepName = "profile3.Relations2d.AddKeypoint"
11313: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
11314: stepName = "profile3.Relations2d.AddKeypoint"
11315: profile3.Relations2d.AddKeypoint(line11, 1, line4, 0)
11316: stepName = "profile3.Relations2d.AddFix"
11317: profile3.Relations2d.AddFix(line4)
11318: stepName = "profile3.Relations2d.AddFix"
11319: profile3.Relations2d.AddFix(line6)
11320: stepName = "profile3.Relations2d.AddFix"
11321: profile3.Relations2d.AddFix(line8)
11322: stepName = "profile3.Relations2d.AddFix"
11323: profile3.Relations2d.AddFix(line10)
11324: stepName = "profile3.End"
11325: validation12 = profile3.[End](1)
11326: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
11327: stepName = "profile3.Visible"
11328: profile3.Visible = False
11329: stepName = "helpers.BodyVolume"
11330: volume13 = BodyVolume(doc)
11331: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11332: array245 = TypedArray("Profile", New Object() {profile3})
11333: model = doc.Models.AddFiniteExtrudedProtrusion(1, array245, PlaneSide(plane1, 2, 2), 0.005)
11334: stepName = "helpers.CheckFeature"
11335: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11336: stepName = "model.ExtrudedProtrusions.Item"
11337: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X04a"
11339: stepName = "helpers.BasePlane"
11340: plane1 = BasePlane(doc, "XY")
11341: stepName = "doc.ProfileSets.Add"
11342: ps2 = doc.ProfileSets.Add()
11343: stepName = "ps2.Profiles.Add"
11344: profile3 = ps2.Profiles.Add(plane1)
11345: stepName = "profile3.Lines2d.AddBy2Points"
11346: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11347: stepName = "profile3.Lines2d.AddBy2Points"
11348: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11349: stepName = "profile3.Lines2d.AddBy2Points"
11350: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11351: stepName = "profile3.Lines2d.AddBy2Points"
11352: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11353: stepName = "profile3.Relations2d.AddKeypoint"
11354: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11355: stepName = "profile3.Relations2d.AddKeypoint"
11356: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11357: stepName = "profile3.Relations2d.AddKeypoint"
11358: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11359: stepName = "profile3.Relations2d.AddKeypoint"
11360: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11361: stepName = "profile3.Relations2d.AddFix"
11362: profile3.Relations2d.AddFix(line4)
11363: stepName = "profile3.Relations2d.AddFix"
11364: profile3.Relations2d.AddFix(line6)
11365: stepName = "profile3.Dimensions.Constraint"
11366: profile3.Dimensions.Constraint = False
11367: stepName = "profile3.Dimensions.AddLength"
11368: dimension8 = profile3.Dimensions.AddLength(line4)
11369: stepName = "profile3.Dimensions.AddLength"
11370: dimension9 = profile3.Dimensions.AddLength(line5)
11371: stepName = "profile3.End"
11372: validation10 = profile3.[End](12)
11373: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11374: stepName = "profile3.Visible"
11375: profile3.Visible = False
11376: stepName = "helpers.BodyVolume"
11377: volume11 = BodyVolume(doc)
11378: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11379: array246 = TypedArray("Profile", New Object() {profile3})
11380: model = doc.Models.AddFiniteExtrudedProtrusion(1, array246, PlaneSide(plane1, 2, 2), 0.01)
11381: stepName = "helpers.CheckFeature"
11382: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11383: stepName = "model.ExtrudedProtrusions.Item"
11384: feature12 = model.ExtrudedProtrusions.Item(1)
11385: stepName = "helpers.FaceAt"
11386: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
11387: stepName = "doc.RefPlanes.AddParallelByDistance"
11388: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
11389: stepName = "doc.ProfileSets.Add"
11390: ps15 = doc.ProfileSets.Add()
11391: stepName = "ps15.Profiles.Add"
11392: profile16 = ps15.Profiles.Add(plane14)
11393: stepName = "profile16.Lines2d.AddBy2Points"
11394: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.015, 0.01, 0), Coordinate(profile16, -0.005, 0.015, 0.01, 1), Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1))
11395: stepName = "profile16.Dimensions.Constraint"
11396: profile16.Dimensions.Constraint = False
11397: stepName = "profile16.Dimensions.AddLength"
11398: dimension18 = profile16.Dimensions.AddLength(line17)
11399: stepName = "profile16.Lines2d.AddBy2Points"
11400: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1))
11401: stepName = "profile16.Dimensions.Constraint"
11402: profile16.Dimensions.Constraint = False
11403: stepName = "profile16.Dimensions.AddLength"
11404: dimension20 = profile16.Dimensions.AddLength(line19)
11405: stepName = "profile16.Lines2d.AddBy2Points"
11406: line21 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.015, 0.01, 0), Coordinate(profile16, 0.005, 0.015, 0.01, 1))
11407: stepName = "profile16.Dimensions.Constraint"
11408: profile16.Dimensions.Constraint = False
11409: stepName = "profile16.Dimensions.AddLength"
11410: dimension22 = profile16.Dimensions.AddLength(line21)
11411: stepName = "profile16.Relations2d.AddKeypoint"
11412: profile16.Relations2d.AddKeypoint(line17, 1, line19, 0)
11413: stepName = "profile16.Relations2d.AddKeypoint"
11414: profile16.Relations2d.AddKeypoint(line19, 1, line21, 0)
11415: stepName = "profile16.Relations2d.AddFix"
11416: profile16.Relations2d.AddFix(line17)
11417: stepName = "helpers.EdgeAt"
11418: edge23 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
11419: stepName = "profile16.ProjectEdge"
11420: profile16.ProjectEdge(edge23)
11421: stepName = "profile16.End"
11422: validation24 = profile16.[End](1)
11423: stepName = "profile16.Visible"
11424: profile16.Visible = False
11425: stepName = "helpers.BodyVolume"
11426: volume26 = BodyVolume(doc)
11427: stepName = "model.ExtrudedProtrusions.AddFinite"
11428: feature25 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 2, 2), 0.005)
11429: stepName = "helpers.CheckFeature"
11430: CheckFeature(doc, feature25, volume26, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "X04b"
11432: stepName = "helpers.BasePlane"
11433: plane1 = BasePlane(doc, "XY")
11434: stepName = "doc.ProfileSets.Add"
11435: ps2 = doc.ProfileSets.Add()
11436: stepName = "ps2.Profiles.Add"
11437: profile3 = ps2.Profiles.Add(plane1)
11438: stepName = "profile3.Lines2d.AddBy2Points"
11439: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11440: stepName = "profile3.Lines2d.AddBy2Points"
11441: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11442: stepName = "profile3.Lines2d.AddBy2Points"
11443: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11444: stepName = "profile3.Lines2d.AddBy2Points"
11445: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11446: stepName = "profile3.Relations2d.AddKeypoint"
11447: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11448: stepName = "profile3.Relations2d.AddKeypoint"
11449: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11450: stepName = "profile3.Relations2d.AddKeypoint"
11451: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11452: stepName = "profile3.Relations2d.AddKeypoint"
11453: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11454: stepName = "profile3.Relations2d.AddFix"
11455: profile3.Relations2d.AddFix(line4)
11456: stepName = "profile3.Relations2d.AddFix"
11457: profile3.Relations2d.AddFix(line6)
11458: stepName = "profile3.Dimensions.Constraint"
11459: profile3.Dimensions.Constraint = False
11460: stepName = "profile3.Dimensions.AddLength"
11461: dimension8 = profile3.Dimensions.AddLength(line4)
11462: stepName = "profile3.Dimensions.AddLength"
11463: dimension9 = profile3.Dimensions.AddLength(line5)
11464: stepName = "profile3.End"
11465: validation10 = profile3.[End](12)
11466: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11467: stepName = "profile3.Visible"
11468: profile3.Visible = False
11469: stepName = "helpers.BodyVolume"
11470: volume11 = BodyVolume(doc)
11471: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11472: array247 = TypedArray("Profile", New Object() {profile3})
11473: model = doc.Models.AddFiniteExtrudedProtrusion(1, array247, PlaneSide(plane1, 2, 2), 0.01)
11474: stepName = "helpers.CheckFeature"
11475: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11476: stepName = "model.ExtrudedProtrusions.Item"
11477: feature12 = model.ExtrudedProtrusions.Item(1)
11478: stepName = "helpers.FaceAt"
11479: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
11480: stepName = "doc.RefPlanes.AddParallelByDistance"
11481: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
11482: stepName = "doc.ProfileSets.Add"
11483: ps15 = doc.ProfileSets.Add()
11484: stepName = "ps15.Profiles.Add"
11485: profile16 = ps15.Profiles.Add(plane14)
11486: stepName = "profile16.Lines2d.AddBy2Points"
11487: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.015, 0.01, 0), Coordinate(profile16, -0.005, 0.015, 0.01, 1), Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1))
11488: stepName = "profile16.Dimensions.Constraint"
11489: profile16.Dimensions.Constraint = False
11490: stepName = "profile16.Dimensions.AddLength"
11491: dimension18 = profile16.Dimensions.AddLength(line17)
11492: stepName = "profile16.Lines2d.AddBy2Points"
11493: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1))
11494: stepName = "profile16.Dimensions.Constraint"
11495: profile16.Dimensions.Constraint = False
11496: stepName = "profile16.Dimensions.AddLength"
11497: dimension20 = profile16.Dimensions.AddLength(line19)
11498: stepName = "profile16.Lines2d.AddBy2Points"
11499: line21 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.015, 0.01, 0), Coordinate(profile16, 0.005, 0.015, 0.01, 1))
11500: stepName = "profile16.Dimensions.Constraint"
11501: profile16.Dimensions.Constraint = False
11502: stepName = "profile16.Dimensions.AddLength"
11503: dimension22 = profile16.Dimensions.AddLength(line21)
11504: stepName = "profile16.Relations2d.AddKeypoint"
11505: profile16.Relations2d.AddKeypoint(line17, 1, line19, 0)
11506: stepName = "profile16.Relations2d.AddKeypoint"
11507: profile16.Relations2d.AddKeypoint(line19, 1, line21, 0)
11508: stepName = "profile16.Relations2d.AddFix"
11509: profile16.Relations2d.AddFix(line17)
11510: stepName = "helpers.EdgeAt"
11511: edge23 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
11512: stepName = "profile16.ProjectEdge"
11513: profile16.ProjectEdge(edge23)
11514: stepName = "profile16.End"
11515: validation24 = profile16.[End](1)
11516: stepName = "profile16.Visible"
11517: profile16.Visible = False
11518: stepName = "helpers.BodyVolume"
11519: volume26 = BodyVolume(doc)
11520: stepName = "model.ExtrudedCutouts.AddFinite"
11521: feature25 = model.ExtrudedCutouts.AddFinite(profile16, 1, PlaneSide(plane14, 2, 1), 0.003)
11522: stepName = "helpers.CheckFeature"
11523: CheckFeature(doc, feature25, volume26, "change", "model.ExtrudedCutouts.AddFinite", False)
            Case "X05a"
11525: stepName = "helpers.BasePlane"
11526: plane1 = BasePlane(doc, "XY")
11527: stepName = "doc.ProfileSets.Add"
11528: ps2 = doc.ProfileSets.Add()
11529: stepName = "ps2.Profiles.Add"
11530: profile3 = ps2.Profiles.Add(plane1)
11531: stepName = "profile3.Lines2d.AddBy2Points"
11532: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
11533: stepName = "profile3.Lines2d.AddBy2Points"
11534: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
11535: stepName = "profile3.Lines2d.AddBy2Points"
11536: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
11537: stepName = "profile3.Lines2d.AddBy2Points"
11538: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11539: stepName = "profile3.Relations2d.AddKeypoint"
11540: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11541: stepName = "profile3.Relations2d.AddKeypoint"
11542: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11543: stepName = "profile3.Relations2d.AddKeypoint"
11544: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11545: stepName = "profile3.Relations2d.AddKeypoint"
11546: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11547: stepName = "profile3.Relations2d.AddFix"
11548: profile3.Relations2d.AddFix(line4)
11549: stepName = "profile3.Relations2d.AddFix"
11550: profile3.Relations2d.AddFix(line6)
11551: stepName = "profile3.End"
11552: validation8 = profile3.[End](1)
11553: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11554: stepName = "profile3.Visible"
11555: profile3.Visible = False
11556: stepName = "helpers.BodyVolume"
11557: volume9 = BodyVolume(doc)
11558: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11559: array248 = TypedArray("Profile", New Object() {profile3})
11560: model = doc.Models.AddFiniteExtrudedProtrusion(1, array248, PlaneSide(plane1, 2, 2), 0.005)
11561: stepName = "helpers.CheckFeature"
11562: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11563: stepName = "model.ExtrudedProtrusions.Item"
11564: feature10 = model.ExtrudedProtrusions.Item(1)
11565: stepName = "helpers.BasePlane"
11566: plane11 = BasePlane(doc, "XY")
11567: stepName = "doc.ProfileSets.Add"
11568: ps12 = doc.ProfileSets.Add()
11569: stepName = "ps12.Profiles.Add"
11570: profile13 = ps12.Profiles.Add(plane11)
11571: stepName = "profile13.Lines2d.AddBy2Points"
11572: line14 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1))
11573: stepName = "profile13.Lines2d.AddBy2Points"
11574: line15 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1))
11575: stepName = "profile13.Lines2d.AddBy2Points"
11576: line16 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1))
11577: stepName = "profile13.Lines2d.AddBy2Points"
11578: line17 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1))
11579: stepName = "profile13.Relations2d.AddKeypoint"
11580: profile13.Relations2d.AddKeypoint(line14, 1, line15, 0)
11581: stepName = "profile13.Relations2d.AddKeypoint"
11582: profile13.Relations2d.AddKeypoint(line15, 1, line16, 0)
11583: stepName = "profile13.Relations2d.AddKeypoint"
11584: profile13.Relations2d.AddKeypoint(line16, 1, line17, 0)
11585: stepName = "profile13.Relations2d.AddKeypoint"
11586: profile13.Relations2d.AddKeypoint(line17, 1, line14, 0)
11587: stepName = "profile13.Relations2d.AddFix"
11588: profile13.Relations2d.AddFix(line14)
11589: stepName = "profile13.Relations2d.AddFix"
11590: profile13.Relations2d.AddFix(line16)
11591: stepName = "profile13.End"
11592: validation18 = profile13.[End](1)
11593: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
11594: stepName = "profile13.Visible"
11595: profile13.Visible = False
11596: stepName = "helpers.BodyVolume"
11597: volume20 = BodyVolume(doc)
11598: stepName = "model.ExtrudedProtrusions.AddFinite"
11599: feature19 = model.ExtrudedProtrusions.AddFinite(profile13, 1, PlaneSide(plane11, 2, 2), 0.01)
11600: stepName = "helpers.CheckFeature"
11601: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "X05b"
11603: stepName = "helpers.BasePlane"
11604: plane1 = BasePlane(doc, "XY")
11605: stepName = "doc.ProfileSets.Add"
11606: ps2 = doc.ProfileSets.Add()
11607: stepName = "ps2.Profiles.Add"
11608: profile3 = ps2.Profiles.Add(plane1)
11609: stepName = "profile3.Lines2d.AddBy2Points"
11610: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
11611: stepName = "profile3.Lines2d.AddBy2Points"
11612: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
11613: stepName = "profile3.Lines2d.AddBy2Points"
11614: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
11615: stepName = "profile3.Lines2d.AddBy2Points"
11616: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11617: stepName = "profile3.Relations2d.AddKeypoint"
11618: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11619: stepName = "profile3.Relations2d.AddKeypoint"
11620: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11621: stepName = "profile3.Relations2d.AddKeypoint"
11622: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11623: stepName = "profile3.Relations2d.AddKeypoint"
11624: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11625: stepName = "profile3.Relations2d.AddFix"
11626: profile3.Relations2d.AddFix(line4)
11627: stepName = "profile3.Relations2d.AddFix"
11628: profile3.Relations2d.AddFix(line6)
11629: stepName = "profile3.End"
11630: validation8 = profile3.[End](1)
11631: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11632: stepName = "profile3.Visible"
11633: profile3.Visible = False
11634: stepName = "helpers.BodyVolume"
11635: volume9 = BodyVolume(doc)
11636: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11637: array249 = TypedArray("Profile", New Object() {profile3})
11638: model = doc.Models.AddFiniteExtrudedProtrusion(1, array249, PlaneSide(plane1, 2, 2), 0.005)
11639: stepName = "helpers.CheckFeature"
11640: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11641: stepName = "model.ExtrudedProtrusions.Item"
11642: feature10 = model.ExtrudedProtrusions.Item(1)
11643: stepName = "helpers.BasePlane"
11644: plane11 = BasePlane(doc, "XY")
11645: stepName = "doc.ProfileSets.Add"
11646: ps12 = doc.ProfileSets.Add()
11647: stepName = "ps12.Profiles.Add"
11648: profile13 = ps12.Profiles.Add(plane11)
11649: stepName = "profile13.Lines2d.AddBy2Points"
11650: line14 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1))
11651: stepName = "profile13.Lines2d.AddBy2Points"
11652: line15 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1))
11653: stepName = "profile13.Lines2d.AddBy2Points"
11654: line16 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1))
11655: stepName = "profile13.Lines2d.AddBy2Points"
11656: line17 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1))
11657: stepName = "profile13.Relations2d.AddKeypoint"
11658: profile13.Relations2d.AddKeypoint(line14, 1, line15, 0)
11659: stepName = "profile13.Relations2d.AddKeypoint"
11660: profile13.Relations2d.AddKeypoint(line15, 1, line16, 0)
11661: stepName = "profile13.Relations2d.AddKeypoint"
11662: profile13.Relations2d.AddKeypoint(line16, 1, line17, 0)
11663: stepName = "profile13.Relations2d.AddKeypoint"
11664: profile13.Relations2d.AddKeypoint(line17, 1, line14, 0)
11665: stepName = "profile13.Relations2d.AddFix"
11666: profile13.Relations2d.AddFix(line14)
11667: stepName = "profile13.Relations2d.AddFix"
11668: profile13.Relations2d.AddFix(line16)
11669: stepName = "profile13.End"
11670: validation18 = profile13.[End](1)
11671: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
11672: stepName = "profile13.Visible"
11673: profile13.Visible = False
11674: stepName = "helpers.BodyVolume"
11675: volume20 = BodyVolume(doc)
11676: stepName = "model.ExtrudedProtrusions.AddFinite"
11677: feature19 = model.ExtrudedProtrusions.AddFinite(profile13, 1, PlaneSide(plane11, 2, 2), 0.015)
11678: stepName = "helpers.CheckFeature"
11679: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "X06a"
11681: stepName = "helpers.BasePlane"
11682: plane1 = BasePlane(doc, "XY")
11683: stepName = "doc.ProfileSets.Add"
11684: ps2 = doc.ProfileSets.Add()
11685: stepName = "ps2.Profiles.Add"
11686: profile3 = ps2.Profiles.Add(plane1)
11687: stepName = "profile3.Lines2d.AddBy2Points"
11688: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
11689: stepName = "profile3.Dimensions.Constraint"
11690: profile3.Dimensions.Constraint = False
11691: stepName = "profile3.Dimensions.AddLength"
11692: dimension5 = profile3.Dimensions.AddLength(line4)
11693: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11694: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
11695: stepName = "profile3.Dimensions.Constraint"
11696: profile3.Dimensions.Constraint = False
11697: stepName = "profile3.Dimensions.AddCircularDiameter"
11698: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
11699: stepName = "profile3.Relations2d.AddKeypoint"
11700: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
11701: stepName = "profile3.Relations2d.AddFix"
11702: profile3.Relations2d.AddFix(line4)
11703: stepName = "profile3.End"
11704: validation8 = profile3.[End](12)
11705: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11706: stepName = "profile3.Visible"
11707: profile3.Visible = False
11708: stepName = "helpers.BodyVolume"
11709: volume9 = BodyVolume(doc)
11710: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11711: array250 = TypedArray("Profile", New Object() {profile3})
11712: model = doc.Models.AddFiniteExtrudedProtrusion(1, array250, PlaneSide(plane1, 2, 2), 0.005)
11713: stepName = "helpers.CheckFeature"
11714: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11715: stepName = "model.ExtrudedProtrusions.Item"
11716: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X06b"
11718: stepName = "helpers.BasePlane"
11719: plane1 = BasePlane(doc, "XY")
11720: stepName = "doc.ProfileSets.Add"
11721: ps2 = doc.ProfileSets.Add()
11722: stepName = "ps2.Profiles.Add"
11723: profile3 = ps2.Profiles.Add(plane1)
11724: stepName = "profile3.Lines2d.AddBy2Points"
11725: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
11726: stepName = "profile3.Dimensions.Constraint"
11727: profile3.Dimensions.Constraint = False
11728: stepName = "profile3.Dimensions.AddLength"
11729: dimension5 = profile3.Dimensions.AddLength(line4)
11730: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11731: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, -0.0, -0.0, 0.0, 0), Coordinate(profile3, -0.0, -0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
11732: stepName = "profile3.Dimensions.Constraint"
11733: profile3.Dimensions.Constraint = False
11734: stepName = "profile3.Dimensions.AddCircularDiameter"
11735: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
11736: stepName = "profile3.Relations2d.AddKeypoint"
11737: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
11738: stepName = "profile3.Relations2d.AddFix"
11739: profile3.Relations2d.AddFix(line4)
11740: stepName = "profile3.End"
11741: validation8 = profile3.[End](12)
11742: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11743: stepName = "profile3.Visible"
11744: profile3.Visible = False
11745: stepName = "helpers.BodyVolume"
11746: volume9 = BodyVolume(doc)
11747: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11748: array251 = TypedArray("Profile", New Object() {profile3})
11749: model = doc.Models.AddFiniteExtrudedProtrusion(1, array251, PlaneSide(plane1, 2, 2), 0.005)
11750: stepName = "helpers.CheckFeature"
11751: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11752: stepName = "model.ExtrudedProtrusions.Item"
11753: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X06c"
11755: stepName = "helpers.BasePlane"
11756: plane1 = BasePlane(doc, "XY")
11757: stepName = "doc.ProfileSets.Add"
11758: ps2 = doc.ProfileSets.Add()
11759: stepName = "ps2.Profiles.Add"
11760: profile3 = ps2.Profiles.Add(plane1)
11761: stepName = "profile3.Lines2d.AddBy2Points"
11762: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.005, 0.0, 0), Coordinate(profile3, -0.01, -0.005, 0.0, 1), Coordinate(profile3, 0.01, -0.005, 0.0, 0), Coordinate(profile3, 0.01, -0.005, 0.0, 1))
11763: stepName = "profile3.Dimensions.Constraint"
11764: profile3.Dimensions.Constraint = False
11765: stepName = "profile3.Dimensions.AddLength"
11766: dimension5 = profile3.Dimensions.AddLength(line4)
11767: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11768: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, -0.005, 0.0, 0), Coordinate(profile3, 0.01, -0.005, 0.0, 1), Coordinate(profile3, 0.01, 0.005, 0.0, 0), Coordinate(profile3, 0.01, 0.005, 0.0, 1))
11769: stepName = "profile3.Dimensions.Constraint"
11770: profile3.Dimensions.Constraint = False
11771: stepName = "profile3.Dimensions.AddCircularDiameter"
11772: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
11773: stepName = "profile3.Lines2d.AddBy2Points"
11774: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.005, 0.0, 0), Coordinate(profile3, 0.01, 0.005, 0.0, 1), Coordinate(profile3, -0.01, 0.005, 0.0, 0), Coordinate(profile3, -0.01, 0.005, 0.0, 1))
11775: stepName = "profile3.Dimensions.Constraint"
11776: profile3.Dimensions.Constraint = False
11777: stepName = "profile3.Dimensions.AddLength"
11778: dimension9 = profile3.Dimensions.AddLength(line8)
11779: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11780: arc10 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.005, 0.0, 0), Coordinate(profile3, -0.01, 0.005, 0.0, 1), Coordinate(profile3, -0.01, -0.005, 0.0, 0), Coordinate(profile3, -0.01, -0.005, 0.0, 1))
11781: stepName = "profile3.Dimensions.Constraint"
11782: profile3.Dimensions.Constraint = False
11783: stepName = "profile3.Dimensions.AddCircularDiameter"
11784: dimension11 = profile3.Dimensions.AddCircularDiameter(arc10)
11785: stepName = "profile3.Relations2d.AddKeypoint"
11786: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
11787: stepName = "profile3.Relations2d.AddKeypoint"
11788: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
11789: stepName = "profile3.Relations2d.AddKeypoint"
11790: profile3.Relations2d.AddKeypoint(line8, 1, arc10, 1)
11791: stepName = "profile3.Relations2d.AddFix"
11792: profile3.Relations2d.AddFix(line4)
11793: stepName = "profile3.End"
11794: validation12 = profile3.[End](12)
11795: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
11796: stepName = "profile3.Visible"
11797: profile3.Visible = False
11798: stepName = "helpers.BodyVolume"
11799: volume13 = BodyVolume(doc)
11800: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11801: array252 = TypedArray("Profile", New Object() {profile3})
11802: model = doc.Models.AddFiniteExtrudedProtrusion(1, array252, PlaneSide(plane1, 2, 2), 0.005)
11803: stepName = "helpers.CheckFeature"
11804: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11805: stepName = "model.ExtrudedProtrusions.Item"
11806: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X07a"
11808: stepName = "helpers.BasePlane"
11809: plane1 = BasePlane(doc, "XY")
11810: stepName = "doc.ProfileSets.Add"
11811: ps2 = doc.ProfileSets.Add()
11812: stepName = "ps2.Profiles.Add"
11813: profile3 = ps2.Profiles.Add(plane1)
11814: stepName = "profile3.Lines2d.AddBy2Points"
11815: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11816: stepName = "profile3.Lines2d.AddBy2Points"
11817: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11818: stepName = "profile3.Lines2d.AddBy2Points"
11819: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11820: stepName = "profile3.Lines2d.AddBy2Points"
11821: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11822: stepName = "profile3.Relations2d.AddKeypoint"
11823: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11824: stepName = "profile3.Relations2d.AddKeypoint"
11825: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11826: stepName = "profile3.Relations2d.AddKeypoint"
11827: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11828: stepName = "profile3.Relations2d.AddKeypoint"
11829: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11830: stepName = "profile3.Relations2d.AddFix"
11831: profile3.Relations2d.AddFix(line4)
11832: stepName = "profile3.Relations2d.AddFix"
11833: profile3.Relations2d.AddFix(line6)
11834: stepName = "profile3.Dimensions.Constraint"
11835: profile3.Dimensions.Constraint = False
11836: stepName = "profile3.Dimensions.AddLength"
11837: dimension8 = profile3.Dimensions.AddLength(line4)
11838: stepName = "profile3.Dimensions.AddLength"
11839: dimension9 = profile3.Dimensions.AddLength(line5)
11840: stepName = "profile3.Lines2d.AddBy2Points"
11841: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11842: stepName = "profile3.ToggleConstruction"
11843: profile3.ToggleConstruction(line10)
11844: stepName = "profile3.Relations2d.AddFix"
11845: profile3.Relations2d.AddFix(line10)
11846: stepName = "profile3.Lines2d.AddBy2Points"
11847: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11848: stepName = "profile3.ToggleConstruction"
11849: profile3.ToggleConstruction(line11)
11850: stepName = "profile3.Relations2d.AddFix"
11851: profile3.Relations2d.AddFix(line11)
11852: stepName = "profile3.End"
11853: validation12 = profile3.[End](1)
11854: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
11855: stepName = "profile3.Visible"
11856: profile3.Visible = False
11857: stepName = "helpers.BodyVolume"
11858: volume13 = BodyVolume(doc)
11859: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11860: array253 = TypedArray("Profile", New Object() {profile3})
11861: model = doc.Models.AddFiniteExtrudedProtrusion(1, array253, PlaneSide(plane1, 2, 2), 0.01)
11862: stepName = "helpers.CheckFeature"
11863: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11864: stepName = "model.ExtrudedProtrusions.Item"
11865: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X07b"
11867: stepName = "helpers.BasePlane"
11868: plane1 = BasePlane(doc, "XY")
11869: stepName = "doc.ProfileSets.Add"
11870: ps2 = doc.ProfileSets.Add()
11871: stepName = "ps2.Profiles.Add"
11872: profile3 = ps2.Profiles.Add(plane1)
11873: stepName = "profile3.Lines2d.AddBy2Points"
11874: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11875: stepName = "profile3.Lines2d.AddBy2Points"
11876: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11877: stepName = "profile3.Lines2d.AddBy2Points"
11878: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11879: stepName = "profile3.Lines2d.AddBy2Points"
11880: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11881: stepName = "profile3.Relations2d.AddKeypoint"
11882: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11883: stepName = "profile3.Relations2d.AddKeypoint"
11884: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11885: stepName = "profile3.Relations2d.AddKeypoint"
11886: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11887: stepName = "profile3.Relations2d.AddKeypoint"
11888: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11889: stepName = "profile3.Relations2d.AddFix"
11890: profile3.Relations2d.AddFix(line4)
11891: stepName = "profile3.Relations2d.AddFix"
11892: profile3.Relations2d.AddFix(line6)
11893: stepName = "profile3.End"
11894: validation8 = profile3.[End](1)
11895: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
11896: stepName = "profile3.Visible"
11897: profile3.Visible = False
11898: stepName = "helpers.BodyVolume"
11899: volume9 = BodyVolume(doc)
11900: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11901: array254 = TypedArray("Profile", New Object() {profile3})
11902: model = doc.Models.AddFiniteExtrudedProtrusion(1, array254, PlaneSide(plane1, 2, 2), 0.01)
11903: stepName = "helpers.CheckFeature"
11904: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11905: stepName = "model.ExtrudedProtrusions.Item"
11906: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X08a"
11908: stepName = "helpers.BasePlane"
11909: plane1 = BasePlane(doc, "XY")
11910: stepName = "doc.ProfileSets.Add"
11911: ps2 = doc.ProfileSets.Add()
11912: stepName = "ps2.Profiles.Add"
11913: profile3 = ps2.Profiles.Add(plane1)
11914: stepName = "profile3.Lines2d.AddBy2Points"
11915: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11916: stepName = "profile3.Dimensions.Constraint"
11917: profile3.Dimensions.Constraint = False
11918: stepName = "profile3.Dimensions.AddLength"
11919: dimension5 = profile3.Dimensions.AddLength(line4)
11920: stepName = "profile3.Lines2d.AddBy2Points"
11921: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.012, 0.0, 0), Coordinate(profile3, 0.01, 0.012, 0.0, 1))
11922: stepName = "profile3.Dimensions.Constraint"
11923: profile3.Dimensions.Constraint = False
11924: stepName = "profile3.Dimensions.AddLength"
11925: dimension7 = profile3.Dimensions.AddLength(line6)
11926: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11927: arc8 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.007, 0.012, 0.0, 0), Coordinate(profile3, 0.007, 0.012, 0.0, 1), Coordinate(profile3, 0.01, 0.012, 0.0, 0), Coordinate(profile3, 0.01, 0.012, 0.0, 1), Coordinate(profile3, 0.007, 0.015, 0.0, 0), Coordinate(profile3, 0.007, 0.015, 0.0, 1))
11928: stepName = "profile3.Dimensions.Constraint"
11929: profile3.Dimensions.Constraint = False
11930: stepName = "profile3.Dimensions.AddCircularDiameter"
11931: dimension9 = profile3.Dimensions.AddCircularDiameter(arc8)
11932: stepName = "profile3.Lines2d.AddBy2Points"
11933: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.007, 0.015, 0.0, 0), Coordinate(profile3, 0.007, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11934: stepName = "profile3.Dimensions.Constraint"
11935: profile3.Dimensions.Constraint = False
11936: stepName = "profile3.Dimensions.AddLength"
11937: dimension11 = profile3.Dimensions.AddLength(line10)
11938: stepName = "profile3.Lines2d.AddBy2Points"
11939: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11940: stepName = "profile3.Dimensions.Constraint"
11941: profile3.Dimensions.Constraint = False
11942: stepName = "profile3.Dimensions.AddLength"
11943: dimension13 = profile3.Dimensions.AddLength(line12)
11944: stepName = "profile3.Relations2d.AddKeypoint"
11945: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
11946: stepName = "profile3.Relations2d.AddKeypoint"
11947: profile3.Relations2d.AddKeypoint(line6, 1, arc8, 1)
11948: stepName = "profile3.Relations2d.AddKeypoint"
11949: profile3.Relations2d.AddKeypoint(arc8, 2, line10, 0)
11950: stepName = "profile3.Relations2d.AddKeypoint"
11951: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
11952: stepName = "profile3.Relations2d.AddFix"
11953: profile3.Relations2d.AddFix(line4)
11954: stepName = "profile3.End"
11955: validation14 = profile3.[End](12)
11956: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
11957: stepName = "profile3.Visible"
11958: profile3.Visible = False
11959: stepName = "helpers.BodyVolume"
11960: volume15 = BodyVolume(doc)
11961: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11962: array255 = TypedArray("Profile", New Object() {profile3})
11963: model = doc.Models.AddFiniteExtrudedProtrusion(1, array255, PlaneSide(plane1, 2, 2), 0.01)
11964: stepName = "helpers.CheckFeature"
11965: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11966: stepName = "model.ExtrudedProtrusions.Item"
11967: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "X08b"
11969: stepName = "helpers.BasePlane"
11970: plane1 = BasePlane(doc, "XY")
11971: stepName = "doc.ProfileSets.Add"
11972: ps2 = doc.ProfileSets.Add()
11973: stepName = "ps2.Profiles.Add"
11974: profile3 = ps2.Profiles.Add(plane1)
11975: stepName = "profile3.Lines2d.AddBy2Points"
11976: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11977: stepName = "profile3.Dimensions.Constraint"
11978: profile3.Dimensions.Constraint = False
11979: stepName = "profile3.Dimensions.AddLength"
11980: dimension5 = profile3.Dimensions.AddLength(line4)
11981: stepName = "profile3.Lines2d.AddBy2Points"
11982: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
11983: stepName = "profile3.Dimensions.Constraint"
11984: profile3.Dimensions.Constraint = False
11985: stepName = "profile3.Dimensions.AddLength"
11986: dimension7 = profile3.Dimensions.AddLength(line6)
11987: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
11988: arc8 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.005, 0.01, 0.0, 0), Coordinate(profile3, 0.005, 0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, 0.005, 0.015, 0.0, 0), Coordinate(profile3, 0.005, 0.015, 0.0, 1))
11989: stepName = "profile3.Dimensions.Constraint"
11990: profile3.Dimensions.Constraint = False
11991: stepName = "profile3.Dimensions.AddCircularDiameter"
11992: dimension9 = profile3.Dimensions.AddCircularDiameter(arc8)
11993: stepName = "profile3.Lines2d.AddBy2Points"
11994: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.015, 0.0, 0), Coordinate(profile3, 0.005, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11995: stepName = "profile3.Dimensions.Constraint"
11996: profile3.Dimensions.Constraint = False
11997: stepName = "profile3.Dimensions.AddLength"
11998: dimension11 = profile3.Dimensions.AddLength(line10)
11999: stepName = "profile3.Lines2d.AddBy2Points"
12000: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12001: stepName = "profile3.Dimensions.Constraint"
12002: profile3.Dimensions.Constraint = False
12003: stepName = "profile3.Dimensions.AddLength"
12004: dimension13 = profile3.Dimensions.AddLength(line12)
12005: stepName = "profile3.Relations2d.AddKeypoint"
12006: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
12007: stepName = "profile3.Relations2d.AddKeypoint"
12008: profile3.Relations2d.AddKeypoint(line6, 1, arc8, 1)
12009: stepName = "profile3.Relations2d.AddKeypoint"
12010: profile3.Relations2d.AddKeypoint(arc8, 2, line10, 0)
12011: stepName = "profile3.Relations2d.AddKeypoint"
12012: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
12013: stepName = "profile3.Relations2d.AddFix"
12014: profile3.Relations2d.AddFix(line4)
12015: stepName = "profile3.End"
12016: validation14 = profile3.[End](12)
12017: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
12018: stepName = "profile3.Visible"
12019: profile3.Visible = False
12020: stepName = "helpers.BodyVolume"
12021: volume15 = BodyVolume(doc)
12022: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12023: array256 = TypedArray("Profile", New Object() {profile3})
12024: model = doc.Models.AddFiniteExtrudedProtrusion(1, array256, PlaneSide(plane1, 2, 2), 0.01)
12025: stepName = "helpers.CheckFeature"
12026: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12027: stepName = "model.ExtrudedProtrusions.Item"
12028: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "X09a"
12030: stepName = "helpers.BasePlane"
12031: plane1 = BasePlane(doc, "XY")
12032: stepName = "doc.ProfileSets.Add"
12033: ps2 = doc.ProfileSets.Add()
12034: stepName = "ps2.Profiles.Add"
12035: profile3 = ps2.Profiles.Add(plane1)
12036: stepName = "profile3.BSplineCurves2d.AddByPointsWithCloseOption"
12037: array257 = TypedArray("Double", New Object() {Coordinate(profile3, -0.02, 0.0, 0.0, 0), Coordinate(profile3, -0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.0, -0.01, 0.0, 0), Coordinate(profile3, 0.0, -0.01, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1)})
12038: spline4 = profile3.BSplineCurves2d.AddByPointsWithCloseOption(4, 4, array257, True)
12039: stepName = "profile3.End"
12040: validation5 = profile3.[End](12)
12041: If CInt(validation5) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation5))
12042: stepName = "profile3.Visible"
12043: profile3.Visible = False
12044: stepName = "helpers.BodyVolume"
12045: volume6 = BodyVolume(doc)
12046: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12047: array258 = TypedArray("Profile", New Object() {profile3})
12048: model = doc.Models.AddFiniteExtrudedProtrusion(1, array258, PlaneSide(plane1, 2, 2), 0.005)
12049: stepName = "helpers.CheckFeature"
12050: CheckFeature(doc, model, volume6, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12051: stepName = "model.ExtrudedProtrusions.Item"
12052: feature7 = model.ExtrudedProtrusions.Item(1)
            Case "X10a"
12054: stepName = "helpers.BasePlane"
12055: plane1 = BasePlane(doc, "XY")
12056: stepName = "doc.ProfileSets.Add"
12057: ps2 = doc.ProfileSets.Add()
12058: stepName = "ps2.Profiles.Add"
12059: profile3 = ps2.Profiles.Add(plane1)
12060: stepName = "profile3.Circles2d.AddByCenterRadius"
12061: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
12062: stepName = "profile3.Relations2d.AddFix"
12063: profile3.Relations2d.AddFix(circle4)
12064: stepName = "profile3.Dimensions.Constraint"
12065: profile3.Dimensions.Constraint = False
12066: stepName = "profile3.Dimensions.AddCircularDiameter"
12067: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12068: stepName = "profile3.Lines2d.AddBy2Points"
12069: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
12070: stepName = "profile3.SetAxisOfRevolution"
12071: axis7 = profile3.SetAxisOfRevolution(axisline6)
12072: stepName = "profile3.End"
12073: validation8 = profile3.[End](12)
12074: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12075: stepName = "profile3.Visible"
12076: profile3.Visible = False
12077: stepName = "helpers.BodyVolume"
12078: volume9 = BodyVolume(doc)
12079: stepName = "doc.Models.AddFiniteBaseHelix"
12080: array259 = TypedArray("Profile", New Object() {profile3})
12081: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array259, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
12082: stepName = "helpers.CheckFeature"
12083: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10b"
12085: stepName = "helpers.BasePlane"
12086: plane1 = BasePlane(doc, "XY")
12087: stepName = "doc.ProfileSets.Add"
12088: ps2 = doc.ProfileSets.Add()
12089: stepName = "ps2.Profiles.Add"
12090: profile3 = ps2.Profiles.Add(plane1)
12091: stepName = "profile3.Circles2d.AddByCenterRadius"
12092: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
12093: stepName = "profile3.Relations2d.AddFix"
12094: profile3.Relations2d.AddFix(circle4)
12095: stepName = "profile3.Dimensions.Constraint"
12096: profile3.Dimensions.Constraint = False
12097: stepName = "profile3.Dimensions.AddCircularDiameter"
12098: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12099: stepName = "profile3.Lines2d.AddBy2Points"
12100: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
12101: stepName = "profile3.SetAxisOfRevolution"
12102: axis7 = profile3.SetAxisOfRevolution(axisline6)
12103: stepName = "profile3.End"
12104: validation8 = profile3.[End](12)
12105: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12106: stepName = "profile3.Visible"
12107: profile3.Visible = False
12108: stepName = "helpers.BodyVolume"
12109: volume9 = BodyVolume(doc)
12110: stepName = "doc.Models.AddFiniteBaseHelix"
12111: array260 = TypedArray("Profile", New Object() {profile3})
12112: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igEnd"), 1, array260, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
12113: stepName = "helpers.CheckFeature"
12114: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10c"
12116: stepName = "helpers.BasePlane"
12117: plane1 = BasePlane(doc, "XY")
12118: stepName = "doc.ProfileSets.Add"
12119: ps2 = doc.ProfileSets.Add()
12120: stepName = "ps2.Profiles.Add"
12121: profile3 = ps2.Profiles.Add(plane1)
12122: stepName = "profile3.Circles2d.AddByCenterRadius"
12123: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
12124: stepName = "profile3.Relations2d.AddFix"
12125: profile3.Relations2d.AddFix(circle4)
12126: stepName = "profile3.Dimensions.Constraint"
12127: profile3.Dimensions.Constraint = False
12128: stepName = "profile3.Dimensions.AddCircularDiameter"
12129: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12130: stepName = "profile3.Lines2d.AddBy2Points"
12131: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
12132: stepName = "profile3.SetAxisOfRevolution"
12133: axis7 = profile3.SetAxisOfRevolution(axisline6)
12134: stepName = "profile3.End"
12135: validation8 = profile3.[End](12)
12136: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12137: stepName = "profile3.Visible"
12138: profile3.Visible = False
12139: stepName = "helpers.BodyVolume"
12140: volume9 = BodyVolume(doc)
12141: stepName = "doc.Models.AddFiniteBaseHelix"
12142: array261 = TypedArray("Profile", New Object() {profile3})
12143: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array261, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igLeft"))
12144: stepName = "helpers.CheckFeature"
12145: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10d"
12147: stepName = "helpers.BasePlane"
12148: plane1 = BasePlane(doc, "XY")
12149: stepName = "doc.ProfileSets.Add"
12150: ps2 = doc.ProfileSets.Add()
12151: stepName = "ps2.Profiles.Add"
12152: profile3 = ps2.Profiles.Add(plane1)
12153: stepName = "profile3.Circles2d.AddByCenterRadius"
12154: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
12155: stepName = "profile3.Relations2d.AddFix"
12156: profile3.Relations2d.AddFix(circle4)
12157: stepName = "profile3.Dimensions.Constraint"
12158: profile3.Dimensions.Constraint = False
12159: stepName = "profile3.Dimensions.AddCircularDiameter"
12160: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12161: stepName = "profile3.Lines2d.AddBy2Points"
12162: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
12163: stepName = "profile3.SetAxisOfRevolution"
12164: axis7 = profile3.SetAxisOfRevolution(axisline6)
12165: stepName = "profile3.End"
12166: validation8 = profile3.[End](12)
12167: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12168: stepName = "profile3.Visible"
12169: profile3.Visible = False
12170: stepName = "helpers.BodyVolume"
12171: volume9 = BodyVolume(doc)
12172: stepName = "doc.Models.AddFiniteBaseHelix"
12173: array262 = TypedArray("Profile", New Object() {profile3})
12174: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array262, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
12175: stepName = "helpers.CheckFeature"
12176: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10e"
12178: stepName = "helpers.BasePlane"
12179: plane1 = BasePlane(doc, "XY")
12180: stepName = "doc.ProfileSets.Add"
12181: ps2 = doc.ProfileSets.Add()
12182: stepName = "ps2.Profiles.Add"
12183: profile3 = ps2.Profiles.Add(plane1)
12184: stepName = "profile3.Circles2d.AddByCenterRadius"
12185: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
12186: stepName = "profile3.Relations2d.AddFix"
12187: profile3.Relations2d.AddFix(circle4)
12188: stepName = "profile3.Dimensions.Constraint"
12189: profile3.Dimensions.Constraint = False
12190: stepName = "profile3.Dimensions.AddCircularDiameter"
12191: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12192: stepName = "profile3.Lines2d.AddBy2Points"
12193: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
12194: stepName = "profile3.SetAxisOfRevolution"
12195: axis7 = profile3.SetAxisOfRevolution(axisline6)
12196: stepName = "profile3.End"
12197: validation8 = profile3.[End](12)
12198: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12199: stepName = "profile3.Visible"
12200: profile3.Visible = False
12201: stepName = "helpers.BodyVolume"
12202: volume9 = BodyVolume(doc)
12203: stepName = "doc.Models.AddFiniteBaseHelix"
12204: array263 = TypedArray("Profile", New Object() {profile3})
12205: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array263, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4.0, ApiConstant("FeaturePropertyConstants", "igRight"))
12206: stepName = "helpers.CheckFeature"
12207: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10g"
12209: stepName = "helpers.BasePlane"
12210: plane1 = BasePlane(doc, "XY")
12211: stepName = "doc.ProfileSets.Add"
12212: ps2 = doc.ProfileSets.Add()
12213: stepName = "ps2.Profiles.Add"
12214: profile3 = ps2.Profiles.Add(plane1)
12215: stepName = "profile3.Circles2d.AddByCenterRadius"
12216: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.008, -0.006, 0.0, 0), Coordinate(profile3, 0.008, -0.006, 0.0, 1), 0.001)
12217: stepName = "profile3.Relations2d.AddFix"
12218: profile3.Relations2d.AddFix(circle4)
12219: stepName = "profile3.Dimensions.Constraint"
12220: profile3.Dimensions.Constraint = False
12221: stepName = "profile3.Dimensions.AddCircularDiameter"
12222: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12223: stepName = "profile3.Lines2d.AddBy2Points"
12224: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.04, 0.0, 0), Coordinate(profile3, 0.03, 0.04, 0.0, 1))
12225: stepName = "profile3.ToggleConstruction"
12226: profile3.ToggleConstruction(line6)
12227: stepName = "profile3.Relations2d.AddFix"
12228: profile3.Relations2d.AddFix(line6)
12229: stepName = "profile3.SetAxisOfRevolution"
12230: axis7 = profile3.SetAxisOfRevolution(line6)
12231: stepName = "profile3.End"
12232: validation8 = profile3.[End](1)
12233: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12234: stepName = "profile3.Visible"
12235: profile3.Visible = False
12236: stepName = "helpers.BodyVolume"
12237: volume9 = BodyVolume(doc)
12238: stepName = "doc.Models.AddFiniteBaseHelix"
12239: array264 = TypedArray("Profile", New Object() {profile3})
12240: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array264, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
12241: stepName = "helpers.CheckFeature"
12242: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X11a"
12244: stepName = "helpers.BasePlane"
12245: plane1 = BasePlane(doc, "XY")
12246: stepName = "doc.ProfileSets.Add"
12247: ps2 = doc.ProfileSets.Add()
12248: stepName = "ps2.Profiles.Add"
12249: profile3 = ps2.Profiles.Add(plane1)
12250: stepName = "profile3.Lines2d.AddBy2Points"
12251: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
12252: stepName = "profile3.Dimensions.Constraint"
12253: profile3.Dimensions.Constraint = False
12254: stepName = "profile3.Dimensions.AddLength"
12255: dimension5 = profile3.Dimensions.AddLength(line4)
12256: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
12257: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
12258: stepName = "profile3.Dimensions.Constraint"
12259: profile3.Dimensions.Constraint = False
12260: stepName = "profile3.Dimensions.AddCircularDiameter"
12261: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
12262: stepName = "profile3.Relations2d.AddKeypoint"
12263: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
12264: stepName = "profile3.Relations2d.AddFix"
12265: profile3.Relations2d.AddFix(line4)
12266: stepName = "profile3.End"
12267: validation8 = profile3.[End](12)
12268: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12269: stepName = "profile3.Visible"
12270: profile3.Visible = False
12271: stepName = "helpers.BodyVolume"
12272: volume9 = BodyVolume(doc)
12273: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12274: array265 = TypedArray("Profile", New Object() {profile3})
12275: model = doc.Models.AddFiniteExtrudedProtrusion(1, array265, PlaneSide(plane1, 2, 2), 0.03)
12276: stepName = "helpers.CheckFeature"
12277: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12278: stepName = "model.ExtrudedProtrusions.Item"
12279: feature10 = model.ExtrudedProtrusions.Item(1)
12280: stepName = "helpers.BasePlane"
12281: plane11 = BasePlane(doc, "XZ")
12282: stepName = "doc.RefPlanes.AddParallelByDistance"
12283: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 1, 2))
12284: stepName = "doc.ProfileSets.Add"
12285: ps13 = doc.ProfileSets.Add()
12286: stepName = "ps13.Profiles.Add"
12287: profile14 = ps13.Profiles.Add(plane12)
12288: stepName = "profile14.Lines2d.AddBy2Points"
12289: line15 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1))
12290: stepName = "profile14.Lines2d.AddBy2Points"
12291: line16 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1))
12292: stepName = "profile14.Lines2d.AddBy2Points"
12293: line17 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1))
12294: stepName = "profile14.Lines2d.AddBy2Points"
12295: line18 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1))
12296: stepName = "profile14.Relations2d.AddKeypoint"
12297: profile14.Relations2d.AddKeypoint(line15, 1, line16, 0)
12298: stepName = "profile14.Relations2d.AddKeypoint"
12299: profile14.Relations2d.AddKeypoint(line16, 1, line17, 0)
12300: stepName = "profile14.Relations2d.AddKeypoint"
12301: profile14.Relations2d.AddKeypoint(line17, 1, line18, 0)
12302: stepName = "profile14.Relations2d.AddKeypoint"
12303: profile14.Relations2d.AddKeypoint(line18, 1, line15, 0)
12304: stepName = "profile14.Relations2d.AddFix"
12305: profile14.Relations2d.AddFix(line15)
12306: stepName = "profile14.Relations2d.AddFix"
12307: profile14.Relations2d.AddFix(line17)
12308: stepName = "profile14.Dimensions.Constraint"
12309: profile14.Dimensions.Constraint = False
12310: stepName = "profile14.Dimensions.AddLength"
12311: dimension19 = profile14.Dimensions.AddLength(line15)
12312: stepName = "profile14.Dimensions.AddLength"
12313: dimension20 = profile14.Dimensions.AddLength(line16)
12314: stepName = "profile14.End"
12315: validation21 = profile14.[End](12)
12316: If CInt(validation21) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation21))
12317: stepName = "profile14.Visible"
12318: profile14.Visible = False
12319: stepName = "helpers.FaceAt"
12320: face23 = FaceAt(model, 0.0, 0.01, 0.015, 0, 1, 0)
12321: stepName = "helpers.FromToFace"
12322: feature22 = FromToFace(model, "ExtrudedProtrusions", profile14, plane12, face23, PlaneSide(plane12, 1, 1))
            Case "X11b"
12324: stepName = "helpers.BasePlane"
12325: plane1 = BasePlane(doc, "XY")
12326: stepName = "doc.ProfileSets.Add"
12327: ps2 = doc.ProfileSets.Add()
12328: stepName = "ps2.Profiles.Add"
12329: profile3 = ps2.Profiles.Add(plane1)
12330: stepName = "profile3.Lines2d.AddBy2Points"
12331: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
12332: stepName = "profile3.Dimensions.Constraint"
12333: profile3.Dimensions.Constraint = False
12334: stepName = "profile3.Dimensions.AddLength"
12335: dimension5 = profile3.Dimensions.AddLength(line4)
12336: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
12337: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
12338: stepName = "profile3.Dimensions.Constraint"
12339: profile3.Dimensions.Constraint = False
12340: stepName = "profile3.Dimensions.AddCircularDiameter"
12341: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
12342: stepName = "profile3.Relations2d.AddKeypoint"
12343: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
12344: stepName = "profile3.Relations2d.AddFix"
12345: profile3.Relations2d.AddFix(line4)
12346: stepName = "profile3.End"
12347: validation8 = profile3.[End](12)
12348: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
12349: stepName = "profile3.Visible"
12350: profile3.Visible = False
12351: stepName = "helpers.BodyVolume"
12352: volume9 = BodyVolume(doc)
12353: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12354: array266 = TypedArray("Profile", New Object() {profile3})
12355: model = doc.Models.AddFiniteExtrudedProtrusion(1, array266, PlaneSide(plane1, 2, 2), 0.03)
12356: stepName = "helpers.CheckFeature"
12357: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12358: stepName = "model.ExtrudedProtrusions.Item"
12359: feature10 = model.ExtrudedProtrusions.Item(1)
12360: stepName = "helpers.BasePlane"
12361: plane11 = BasePlane(doc, "XZ")
12362: stepName = "doc.RefPlanes.AddParallelByDistance"
12363: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 1, 2))
12364: stepName = "doc.ProfileSets.Add"
12365: ps13 = doc.ProfileSets.Add()
12366: stepName = "ps13.Profiles.Add"
12367: profile14 = ps13.Profiles.Add(plane12)
12368: stepName = "profile14.Lines2d.AddBy2Points"
12369: line15 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1))
12370: stepName = "profile14.Lines2d.AddBy2Points"
12371: line16 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1))
12372: stepName = "profile14.Lines2d.AddBy2Points"
12373: line17 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1))
12374: stepName = "profile14.Lines2d.AddBy2Points"
12375: line18 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1))
12376: stepName = "profile14.Relations2d.AddKeypoint"
12377: profile14.Relations2d.AddKeypoint(line15, 1, line16, 0)
12378: stepName = "profile14.Relations2d.AddKeypoint"
12379: profile14.Relations2d.AddKeypoint(line16, 1, line17, 0)
12380: stepName = "profile14.Relations2d.AddKeypoint"
12381: profile14.Relations2d.AddKeypoint(line17, 1, line18, 0)
12382: stepName = "profile14.Relations2d.AddKeypoint"
12383: profile14.Relations2d.AddKeypoint(line18, 1, line15, 0)
12384: stepName = "profile14.Relations2d.AddFix"
12385: profile14.Relations2d.AddFix(line15)
12386: stepName = "profile14.Relations2d.AddFix"
12387: profile14.Relations2d.AddFix(line17)
12388: stepName = "profile14.Dimensions.Constraint"
12389: profile14.Dimensions.Constraint = False
12390: stepName = "profile14.Dimensions.AddLength"
12391: dimension19 = profile14.Dimensions.AddLength(line15)
12392: stepName = "profile14.Dimensions.AddLength"
12393: dimension20 = profile14.Dimensions.AddLength(line16)
12394: stepName = "profile14.End"
12395: validation21 = profile14.[End](12)
12396: If CInt(validation21) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation21))
12397: stepName = "profile14.Visible"
12398: profile14.Visible = False
12399: stepName = "helpers.FaceAt"
12400: face23 = FaceAt(model, 0.0, 0.0, 0.015, 0, -1, 0)
12401: stepName = "helpers.FromToFace"
12402: feature22 = FromToFace(model, "ExtrudedProtrusions", profile14, plane12, face23, PlaneSide(plane12, 1, 1))
            Case "X12a"
12404: stepName = "helpers.BasePlane"
12405: plane1 = BasePlane(doc, "XY")
12406: stepName = "doc.ProfileSets.Add"
12407: ps2 = doc.ProfileSets.Add()
12408: stepName = "ps2.Profiles.Add"
12409: profile3 = ps2.Profiles.Add(plane1)
12410: stepName = "profile3.Lines2d.AddBy2Points"
12411: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
12412: stepName = "profile3.Lines2d.AddBy2Points"
12413: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
12414: stepName = "profile3.Lines2d.AddBy2Points"
12415: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
12416: stepName = "profile3.Lines2d.AddBy2Points"
12417: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
12418: stepName = "profile3.Relations2d.AddKeypoint"
12419: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12420: stepName = "profile3.Relations2d.AddKeypoint"
12421: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12422: stepName = "profile3.Relations2d.AddKeypoint"
12423: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12424: stepName = "profile3.Relations2d.AddKeypoint"
12425: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12426: stepName = "profile3.Relations2d.AddFix"
12427: profile3.Relations2d.AddFix(line4)
12428: stepName = "profile3.Relations2d.AddFix"
12429: profile3.Relations2d.AddFix(line6)
12430: stepName = "profile3.Dimensions.Constraint"
12431: profile3.Dimensions.Constraint = False
12432: stepName = "profile3.Dimensions.AddLength"
12433: dimension8 = profile3.Dimensions.AddLength(line4)
12434: stepName = "profile3.Dimensions.AddLength"
12435: dimension9 = profile3.Dimensions.AddLength(line5)
12436: stepName = "profile3.End"
12437: validation10 = profile3.[End](12)
12438: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12439: stepName = "profile3.Visible"
12440: profile3.Visible = False
12441: stepName = "helpers.BodyVolume"
12442: volume11 = BodyVolume(doc)
12443: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12444: array267 = TypedArray("Profile", New Object() {profile3})
12445: model = doc.Models.AddFiniteExtrudedProtrusion(1, array267, PlaneSide(plane1, 2, 2), 0.005)
12446: stepName = "helpers.CheckFeature"
12447: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12448: stepName = "model.ExtrudedProtrusions.Item"
12449: feature12 = model.ExtrudedProtrusions.Item(1)
12450: stepName = "helpers.FaceAt"
12451: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
12452: stepName = "doc.RefPlanes.AddParallelByDistance"
12453: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12454: stepName = "doc.ProfileSets.Add"
12455: ps15 = doc.ProfileSets.Add()
12456: stepName = "ps15.Profiles.Add"
12457: profile16 = ps15.Profiles.Add(plane14)
12458: stepName = "profile16.Holes2d.Add"
12459: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
12460: stepName = "profile16.End"
12461: validation18 = profile16.[End](1)
12462: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
12463: stepName = "profile16.Visible"
12464: profile16.Visible = False
12465: stepName = "doc.HoleDataCollection.Add"
12466: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
12467: stepName = "helpers.BodyVolume"
12468: volume21 = BodyVolume(doc)
12469: stepName = "model.Holes.AddThroughAll"
12470: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
12471: stepName = "helpers.CheckFeature"
12472: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
12473: stepName = "helpers.BasePlane"
12474: plane22 = BasePlane(doc, "XY")
12475: stepName = "helpers.BodyVolume"
12476: volume24 = BodyVolume(doc)
12477: stepName = "model.Patterns.AddByRectangular"
12478: array268 = TypedArray("Hole", New Object() {hole20})
12479: pattern23 = model.Patterns.AddByRectangular(1, array268, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
12480: stepName = "helpers.CheckFeature"
12481: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "X12b"
12483: stepName = "helpers.BasePlane"
12484: plane1 = BasePlane(doc, "XY")
12485: stepName = "doc.ProfileSets.Add"
12486: ps2 = doc.ProfileSets.Add()
12487: stepName = "ps2.Profiles.Add"
12488: profile3 = ps2.Profiles.Add(plane1)
12489: stepName = "profile3.Lines2d.AddBy2Points"
12490: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
12491: stepName = "profile3.Lines2d.AddBy2Points"
12492: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
12493: stepName = "profile3.Lines2d.AddBy2Points"
12494: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
12495: stepName = "profile3.Lines2d.AddBy2Points"
12496: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
12497: stepName = "profile3.Relations2d.AddKeypoint"
12498: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12499: stepName = "profile3.Relations2d.AddKeypoint"
12500: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12501: stepName = "profile3.Relations2d.AddKeypoint"
12502: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12503: stepName = "profile3.Relations2d.AddKeypoint"
12504: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12505: stepName = "profile3.Relations2d.AddFix"
12506: profile3.Relations2d.AddFix(line4)
12507: stepName = "profile3.Relations2d.AddFix"
12508: profile3.Relations2d.AddFix(line6)
12509: stepName = "profile3.Dimensions.Constraint"
12510: profile3.Dimensions.Constraint = False
12511: stepName = "profile3.Dimensions.AddLength"
12512: dimension8 = profile3.Dimensions.AddLength(line4)
12513: stepName = "profile3.Dimensions.AddLength"
12514: dimension9 = profile3.Dimensions.AddLength(line5)
12515: stepName = "profile3.End"
12516: validation10 = profile3.[End](12)
12517: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12518: stepName = "profile3.Visible"
12519: profile3.Visible = False
12520: stepName = "helpers.BodyVolume"
12521: volume11 = BodyVolume(doc)
12522: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12523: array269 = TypedArray("Profile", New Object() {profile3})
12524: model = doc.Models.AddFiniteExtrudedProtrusion(1, array269, PlaneSide(plane1, 2, 2), 0.005)
12525: stepName = "helpers.CheckFeature"
12526: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12527: stepName = "model.ExtrudedProtrusions.Item"
12528: feature12 = model.ExtrudedProtrusions.Item(1)
12529: stepName = "helpers.FaceAt"
12530: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
12531: stepName = "doc.RefPlanes.AddParallelByDistance"
12532: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12533: stepName = "doc.ProfileSets.Add"
12534: ps15 = doc.ProfileSets.Add()
12535: stepName = "ps15.Profiles.Add"
12536: profile16 = ps15.Profiles.Add(plane14)
12537: stepName = "profile16.Holes2d.Add"
12538: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
12539: stepName = "profile16.End"
12540: validation18 = profile16.[End](1)
12541: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
12542: stepName = "profile16.Visible"
12543: profile16.Visible = False
12544: stepName = "doc.HoleDataCollection.Add"
12545: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
12546: stepName = "helpers.BodyVolume"
12547: volume21 = BodyVolume(doc)
12548: stepName = "model.Holes.AddThroughAll"
12549: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
12550: stepName = "helpers.CheckFeature"
12551: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
12552: stepName = "helpers.BasePlane"
12553: plane22 = BasePlane(doc, "XY")
12554: stepName = "helpers.BodyVolume"
12555: volume24 = BodyVolume(doc)
12556: stepName = "model.Patterns.AddByRectangular"
12557: array270 = TypedArray("Hole", New Object() {hole20})
12558: pattern23 = model.Patterns.AddByRectangular(1, array270, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 5)
12559: stepName = "helpers.CheckFeature"
12560: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
12561: stepName = "helpers.CheckHolePattern"
12562: CheckHolePattern(model, 0.004, -0.02, 0.0, 0.0, 0.01)
            Case "X12c"
12564: stepName = "helpers.BasePlane"
12565: plane1 = BasePlane(doc, "XY")
12566: stepName = "doc.ProfileSets.Add"
12567: ps2 = doc.ProfileSets.Add()
12568: stepName = "ps2.Profiles.Add"
12569: profile3 = ps2.Profiles.Add(plane1)
12570: stepName = "profile3.Lines2d.AddBy2Points"
12571: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
12572: stepName = "profile3.Lines2d.AddBy2Points"
12573: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
12574: stepName = "profile3.Lines2d.AddBy2Points"
12575: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
12576: stepName = "profile3.Lines2d.AddBy2Points"
12577: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
12578: stepName = "profile3.Relations2d.AddKeypoint"
12579: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12580: stepName = "profile3.Relations2d.AddKeypoint"
12581: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12582: stepName = "profile3.Relations2d.AddKeypoint"
12583: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12584: stepName = "profile3.Relations2d.AddKeypoint"
12585: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12586: stepName = "profile3.Relations2d.AddFix"
12587: profile3.Relations2d.AddFix(line4)
12588: stepName = "profile3.Relations2d.AddFix"
12589: profile3.Relations2d.AddFix(line6)
12590: stepName = "profile3.Dimensions.Constraint"
12591: profile3.Dimensions.Constraint = False
12592: stepName = "profile3.Dimensions.AddLength"
12593: dimension8 = profile3.Dimensions.AddLength(line4)
12594: stepName = "profile3.Dimensions.AddLength"
12595: dimension9 = profile3.Dimensions.AddLength(line5)
12596: stepName = "profile3.End"
12597: validation10 = profile3.[End](12)
12598: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12599: stepName = "profile3.Visible"
12600: profile3.Visible = False
12601: stepName = "helpers.BodyVolume"
12602: volume11 = BodyVolume(doc)
12603: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12604: array271 = TypedArray("Profile", New Object() {profile3})
12605: model = doc.Models.AddFiniteExtrudedProtrusion(1, array271, PlaneSide(plane1, 2, 2), 0.005)
12606: stepName = "helpers.CheckFeature"
12607: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12608: stepName = "model.ExtrudedProtrusions.Item"
12609: feature12 = model.ExtrudedProtrusions.Item(1)
12610: stepName = "helpers.FaceAt"
12611: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
12612: stepName = "doc.RefPlanes.AddParallelByDistance"
12613: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12614: stepName = "doc.ProfileSets.Add"
12615: ps15 = doc.ProfileSets.Add()
12616: stepName = "ps15.Profiles.Add"
12617: profile16 = ps15.Profiles.Add(plane14)
12618: stepName = "profile16.Holes2d.Add"
12619: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
12620: stepName = "profile16.End"
12621: validation18 = profile16.[End](1)
12622: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
12623: stepName = "profile16.Visible"
12624: profile16.Visible = False
12625: stepName = "doc.HoleDataCollection.Add"
12626: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
12627: stepName = "helpers.BodyVolume"
12628: volume21 = BodyVolume(doc)
12629: stepName = "model.Holes.AddThroughAll"
12630: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
12631: stepName = "helpers.CheckFeature"
12632: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
12633: stepName = "helpers.BasePlane"
12634: plane22 = BasePlane(doc, "XY")
12635: stepName = "helpers.BodyVolume"
12636: volume24 = BodyVolume(doc)
12637: stepName = "model.Patterns.AddByRectangular"
12638: array272 = TypedArray("Hole", New Object() {hole20})
12639: pattern23 = model.Patterns.AddByRectangular(1, array272, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 2)
12640: stepName = "helpers.CheckFeature"
12641: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
12642: stepName = "helpers.CheckHolePattern"
12643: CheckHolePattern(model, 0.004, 0.0, 0.02, -0.01, 0.0)
            Case "X13a"
12645: stepName = "helpers.BasePlane"
12646: plane1 = BasePlane(doc, "XZ")
12647: stepName = "doc.ProfileSets.Add"
12648: ps2 = doc.ProfileSets.Add()
12649: stepName = "ps2.Profiles.Add"
12650: profile3 = ps2.Profiles.Add(plane1)
12651: stepName = "profile3.Lines2d.AddBy2Points"
12652: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
12653: stepName = "profile3.Lines2d.AddBy2Points"
12654: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
12655: stepName = "profile3.Lines2d.AddBy2Points"
12656: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
12657: stepName = "profile3.Lines2d.AddBy2Points"
12658: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
12659: stepName = "profile3.Relations2d.AddKeypoint"
12660: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12661: stepName = "profile3.Relations2d.AddKeypoint"
12662: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12663: stepName = "profile3.Relations2d.AddKeypoint"
12664: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12665: stepName = "profile3.Relations2d.AddKeypoint"
12666: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12667: stepName = "profile3.Relations2d.AddFix"
12668: profile3.Relations2d.AddFix(line4)
12669: stepName = "profile3.Relations2d.AddFix"
12670: profile3.Relations2d.AddFix(line6)
12671: stepName = "profile3.Dimensions.Constraint"
12672: profile3.Dimensions.Constraint = False
12673: stepName = "profile3.Dimensions.AddLength"
12674: dimension8 = profile3.Dimensions.AddLength(line4)
12675: stepName = "profile3.Dimensions.AddLength"
12676: dimension9 = profile3.Dimensions.AddLength(line5)
12677: stepName = "profile3.End"
12678: validation10 = profile3.[End](12)
12679: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12680: stepName = "profile3.Visible"
12681: profile3.Visible = False
12682: stepName = "profile3.Lines2d.AddBy2Points"
12683: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
12684: stepName = "profile3.SetAxisOfRevolution"
12685: axis12 = profile3.SetAxisOfRevolution(axisline11)
12686: stepName = "helpers.BodyVolume"
12687: volume13 = BodyVolume(doc)
12688: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
12689: array273 = TypedArray("Profile", New Object() {profile3})
12690: model = doc.Models.AddFiniteRevolvedProtrusion(1, array273, axis12, 2, 4.71238898038469)
12691: stepName = "helpers.CheckFeature"
12692: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
12693: stepName = "model.RevolvedProtrusions.Item"
12694: feature14 = model.RevolvedProtrusions.Item(1)
            Case "X13b"
12696: stepName = "helpers.BasePlane"
12697: plane1 = BasePlane(doc, "XZ")
12698: stepName = "doc.ProfileSets.Add"
12699: ps2 = doc.ProfileSets.Add()
12700: stepName = "ps2.Profiles.Add"
12701: profile3 = ps2.Profiles.Add(plane1)
12702: stepName = "profile3.Lines2d.AddBy2Points"
12703: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
12704: stepName = "profile3.Lines2d.AddBy2Points"
12705: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
12706: stepName = "profile3.Lines2d.AddBy2Points"
12707: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
12708: stepName = "profile3.Lines2d.AddBy2Points"
12709: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
12710: stepName = "profile3.Relations2d.AddKeypoint"
12711: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12712: stepName = "profile3.Relations2d.AddKeypoint"
12713: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12714: stepName = "profile3.Relations2d.AddKeypoint"
12715: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12716: stepName = "profile3.Relations2d.AddKeypoint"
12717: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12718: stepName = "profile3.Relations2d.AddFix"
12719: profile3.Relations2d.AddFix(line4)
12720: stepName = "profile3.Relations2d.AddFix"
12721: profile3.Relations2d.AddFix(line6)
12722: stepName = "profile3.Dimensions.Constraint"
12723: profile3.Dimensions.Constraint = False
12724: stepName = "profile3.Dimensions.AddLength"
12725: dimension8 = profile3.Dimensions.AddLength(line4)
12726: stepName = "profile3.Dimensions.AddLength"
12727: dimension9 = profile3.Dimensions.AddLength(line5)
12728: stepName = "profile3.End"
12729: validation10 = profile3.[End](12)
12730: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12731: stepName = "profile3.Visible"
12732: profile3.Visible = False
12733: stepName = "profile3.Lines2d.AddBy2Points"
12734: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
12735: stepName = "profile3.SetAxisOfRevolution"
12736: axis12 = profile3.SetAxisOfRevolution(axisline11)
12737: stepName = "helpers.BodyVolume"
12738: volume13 = BodyVolume(doc)
12739: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
12740: array274 = TypedArray("Profile", New Object() {profile3})
12741: model = doc.Models.AddFiniteRevolvedProtrusion(1, array274, axis12, 1, 4.71238898038469)
12742: stepName = "helpers.CheckFeature"
12743: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
12744: stepName = "model.RevolvedProtrusions.Item"
12745: feature14 = model.RevolvedProtrusions.Item(1)
            Case "X14a"
12747: stepName = "helpers.BasePlane"
12748: plane1 = BasePlane(doc, "XY")
12749: stepName = "doc.ProfileSets.Add"
12750: ps2 = doc.ProfileSets.Add()
12751: stepName = "ps2.Profiles.Add"
12752: profile3 = ps2.Profiles.Add(plane1)
12753: stepName = "profile3.Lines2d.AddBy2Points"
12754: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
12755: stepName = "profile3.Lines2d.AddBy2Points"
12756: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
12757: stepName = "profile3.Lines2d.AddBy2Points"
12758: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12759: stepName = "profile3.Lines2d.AddBy2Points"
12760: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12761: stepName = "profile3.Relations2d.AddKeypoint"
12762: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12763: stepName = "profile3.Relations2d.AddKeypoint"
12764: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12765: stepName = "profile3.Relations2d.AddKeypoint"
12766: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12767: stepName = "profile3.Relations2d.AddKeypoint"
12768: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12769: stepName = "profile3.Relations2d.AddFix"
12770: profile3.Relations2d.AddFix(line4)
12771: stepName = "profile3.Relations2d.AddFix"
12772: profile3.Relations2d.AddFix(line6)
12773: stepName = "profile3.Dimensions.Constraint"
12774: profile3.Dimensions.Constraint = False
12775: stepName = "profile3.Dimensions.AddLength"
12776: dimension8 = profile3.Dimensions.AddLength(line4)
12777: stepName = "profile3.Dimensions.AddLength"
12778: dimension9 = profile3.Dimensions.AddLength(line5)
12779: stepName = "profile3.End"
12780: validation10 = profile3.[End](12)
12781: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12782: stepName = "profile3.Visible"
12783: profile3.Visible = False
12784: stepName = "helpers.BodyVolume"
12785: volume11 = BodyVolume(doc)
12786: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12787: array275 = TypedArray("Profile", New Object() {profile3})
12788: model = doc.Models.AddFiniteExtrudedProtrusion(1, array275, PlaneSide(plane1, 2, 2), 0.01)
12789: stepName = "helpers.CheckFeature"
12790: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12791: stepName = "model.ExtrudedProtrusions.Item"
12792: feature12 = model.ExtrudedProtrusions.Item(1)
12793: stepName = "helpers.FaceAt"
12794: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
12795: stepName = "doc.RefPlanes.AddParallelByDistance"
12796: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12797: stepName = "doc.ProfileSets.Add"
12798: ps15 = doc.ProfileSets.Add()
12799: stepName = "ps15.Profiles.Add"
12800: profile16 = ps15.Profiles.Add(plane14)
12801: stepName = "profile16.Lines2d.AddBy2Points"
12802: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
12803: stepName = "profile16.Lines2d.AddBy2Points"
12804: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
12805: stepName = "profile16.Lines2d.AddBy2Points"
12806: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
12807: stepName = "profile16.Lines2d.AddBy2Points"
12808: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
12809: stepName = "profile16.Relations2d.AddKeypoint"
12810: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
12811: stepName = "profile16.Relations2d.AddKeypoint"
12812: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
12813: stepName = "profile16.Relations2d.AddKeypoint"
12814: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
12815: stepName = "profile16.Relations2d.AddKeypoint"
12816: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
12817: stepName = "profile16.Relations2d.AddFix"
12818: profile16.Relations2d.AddFix(line17)
12819: stepName = "profile16.Relations2d.AddFix"
12820: profile16.Relations2d.AddFix(line19)
12821: stepName = "profile16.Dimensions.Constraint"
12822: profile16.Dimensions.Constraint = False
12823: stepName = "profile16.Dimensions.AddLength"
12824: dimension21 = profile16.Dimensions.AddLength(line17)
12825: stepName = "profile16.Dimensions.AddLength"
12826: dimension22 = profile16.Dimensions.AddLength(line18)
12827: stepName = "profile16.End"
12828: validation23 = profile16.[End](1)
12829: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
12830: stepName = "profile16.Visible"
12831: profile16.Visible = False
12832: stepName = "helpers.BodyVolume"
12833: volume25 = BodyVolume(doc)
12834: stepName = "model.ExtrudedProtrusions.AddFinite"
12835: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
12836: stepName = "helpers.CheckFeature"
12837: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
12838: stepName = "helpers.EdgeAt"
12839: edge26 = EdgeAt(model, -0.0025, 0.0175, 0.0025, 1)
12840: stepName = "helpers.EdgeAt"
12841: edge27 = EdgeAt(model, -0.0025, 0.0175, 0.0075, 1)
12842: stepName = "helpers.EdgeAt"
12843: edge28 = EdgeAt(model, 0.0025, 0.0175, 0.0025, 1)
12844: stepName = "helpers.EdgeAt"
12845: edge29 = EdgeAt(model, 0.0025, 0.0175, 0.0075, 1)
12846: stepName = "helpers.BodyVolume"
12847: volume31 = BodyVolume(doc)
12848: stepName = "model.Rounds.Add"
12849: array276 = TypedArray("Edge", New Object() {edge26, edge27, edge28, edge29})
12850: array277 = TypedArray("Double", New Object() {0.001, 0.001, 0.001, 0.001})
12851: round30 = model.Rounds.Add(4, array276, array277)
12852: stepName = "helpers.CheckFeature"
12853: CheckFeature(doc, round30, volume31, "change", "model.Rounds.Add", False)
12854: stepName = "helpers.BasePlane"
12855: plane32 = BasePlane(doc, "XZ")
12856: stepName = "helpers.BodyVolume"
12857: volume34 = BodyVolume(doc)
12858: stepName = "model.MirrorCopies.Add"
12859: array278 = TypedArray("Object", New Object() {feature24, round30})
12860: mirror33 = model.MirrorCopies.Add(plane32, 2, array278)
12861: stepName = "helpers.CheckFeature"
12862: CheckFeature(doc, mirror33, volume34, "change", "model.MirrorCopies.Add", False)
            Case "X14b"
12864: stepName = "helpers.BasePlane"
12865: plane1 = BasePlane(doc, "XY")
12866: stepName = "doc.ProfileSets.Add"
12867: ps2 = doc.ProfileSets.Add()
12868: stepName = "ps2.Profiles.Add"
12869: profile3 = ps2.Profiles.Add(plane1)
12870: stepName = "profile3.Lines2d.AddBy2Points"
12871: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
12872: stepName = "profile3.Lines2d.AddBy2Points"
12873: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
12874: stepName = "profile3.Lines2d.AddBy2Points"
12875: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12876: stepName = "profile3.Lines2d.AddBy2Points"
12877: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12878: stepName = "profile3.Relations2d.AddKeypoint"
12879: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12880: stepName = "profile3.Relations2d.AddKeypoint"
12881: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12882: stepName = "profile3.Relations2d.AddKeypoint"
12883: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12884: stepName = "profile3.Relations2d.AddKeypoint"
12885: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12886: stepName = "profile3.Relations2d.AddFix"
12887: profile3.Relations2d.AddFix(line4)
12888: stepName = "profile3.Relations2d.AddFix"
12889: profile3.Relations2d.AddFix(line6)
12890: stepName = "profile3.Dimensions.Constraint"
12891: profile3.Dimensions.Constraint = False
12892: stepName = "profile3.Dimensions.AddLength"
12893: dimension8 = profile3.Dimensions.AddLength(line4)
12894: stepName = "profile3.Dimensions.AddLength"
12895: dimension9 = profile3.Dimensions.AddLength(line5)
12896: stepName = "profile3.End"
12897: validation10 = profile3.[End](12)
12898: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12899: stepName = "profile3.Visible"
12900: profile3.Visible = False
12901: stepName = "helpers.BodyVolume"
12902: volume11 = BodyVolume(doc)
12903: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12904: array279 = TypedArray("Profile", New Object() {profile3})
12905: model = doc.Models.AddFiniteExtrudedProtrusion(1, array279, PlaneSide(plane1, 2, 2), 0.01)
12906: stepName = "helpers.CheckFeature"
12907: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12908: stepName = "model.ExtrudedProtrusions.Item"
12909: feature12 = model.ExtrudedProtrusions.Item(1)
12910: stepName = "helpers.FaceAt"
12911: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
12912: stepName = "doc.RefPlanes.AddParallelByDistance"
12913: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12914: stepName = "doc.ProfileSets.Add"
12915: ps15 = doc.ProfileSets.Add()
12916: stepName = "ps15.Profiles.Add"
12917: profile16 = ps15.Profiles.Add(plane14)
12918: stepName = "profile16.Lines2d.AddBy2Points"
12919: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
12920: stepName = "profile16.Lines2d.AddBy2Points"
12921: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
12922: stepName = "profile16.Lines2d.AddBy2Points"
12923: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
12924: stepName = "profile16.Lines2d.AddBy2Points"
12925: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
12926: stepName = "profile16.Relations2d.AddKeypoint"
12927: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
12928: stepName = "profile16.Relations2d.AddKeypoint"
12929: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
12930: stepName = "profile16.Relations2d.AddKeypoint"
12931: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
12932: stepName = "profile16.Relations2d.AddKeypoint"
12933: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
12934: stepName = "profile16.Relations2d.AddFix"
12935: profile16.Relations2d.AddFix(line17)
12936: stepName = "profile16.Relations2d.AddFix"
12937: profile16.Relations2d.AddFix(line19)
12938: stepName = "profile16.Dimensions.Constraint"
12939: profile16.Dimensions.Constraint = False
12940: stepName = "profile16.Dimensions.AddLength"
12941: dimension21 = profile16.Dimensions.AddLength(line17)
12942: stepName = "profile16.Dimensions.AddLength"
12943: dimension22 = profile16.Dimensions.AddLength(line18)
12944: stepName = "profile16.End"
12945: validation23 = profile16.[End](1)
12946: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
12947: stepName = "profile16.Visible"
12948: profile16.Visible = False
12949: stepName = "helpers.BodyVolume"
12950: volume25 = BodyVolume(doc)
12951: stepName = "model.ExtrudedProtrusions.AddFinite"
12952: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
12953: stepName = "helpers.CheckFeature"
12954: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
12955: stepName = "helpers.EdgeAt"
12956: edge26 = EdgeAt(model, -0.0025, 0.0175, 0.0025, 1)
12957: stepName = "helpers.EdgeAt"
12958: edge27 = EdgeAt(model, -0.0025, 0.0175, 0.0075, 1)
12959: stepName = "helpers.EdgeAt"
12960: edge28 = EdgeAt(model, 0.0025, 0.0175, 0.0025, 1)
12961: stepName = "helpers.EdgeAt"
12962: edge29 = EdgeAt(model, 0.0025, 0.0175, 0.0075, 1)
12963: stepName = "helpers.BodyVolume"
12964: volume31 = BodyVolume(doc)
12965: stepName = "model.Rounds.Add"
12966: array280 = TypedArray("Edge", New Object() {edge26, edge27, edge28, edge29})
12967: array281 = TypedArray("Double", New Object() {0.001, 0.001, 0.001, 0.001})
12968: round30 = model.Rounds.Add(4, array280, array281)
12969: stepName = "helpers.CheckFeature"
12970: CheckFeature(doc, round30, volume31, "change", "model.Rounds.Add", False)
12971: stepName = "helpers.BasePlane"
12972: plane32 = BasePlane(doc, "XZ")
12973: stepName = "helpers.BodyVolume"
12974: volume34 = BodyVolume(doc)
12975: stepName = "model.MirrorCopies.Add"
12976: array282 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
12977: mirror33 = model.MirrorCopies.Add(plane32, 1, array282)
12978: stepName = "helpers.CheckFeature"
12979: CheckFeature(doc, mirror33, volume34, "add", "model.MirrorCopies.Add", False)
            Case "X15a"
12981: stepName = "helpers.BasePlane"
12982: plane1 = BasePlane(doc, "XY")
12983: stepName = "doc.ProfileSets.Add"
12984: ps2 = doc.ProfileSets.Add()
12985: stepName = "ps2.Profiles.Add"
12986: profile3 = ps2.Profiles.Add(plane1)
12987: stepName = "profile3.Lines2d.AddBy2Points"
12988: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
12989: stepName = "profile3.Lines2d.AddBy2Points"
12990: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
12991: stepName = "profile3.Lines2d.AddBy2Points"
12992: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12993: stepName = "profile3.Lines2d.AddBy2Points"
12994: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12995: stepName = "profile3.Relations2d.AddKeypoint"
12996: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12997: stepName = "profile3.Relations2d.AddKeypoint"
12998: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12999: stepName = "profile3.Relations2d.AddKeypoint"
13000: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13001: stepName = "profile3.Relations2d.AddKeypoint"
13002: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13003: stepName = "profile3.Relations2d.AddFix"
13004: profile3.Relations2d.AddFix(line4)
13005: stepName = "profile3.Relations2d.AddFix"
13006: profile3.Relations2d.AddFix(line6)
13007: stepName = "profile3.Dimensions.Constraint"
13008: profile3.Dimensions.Constraint = False
13009: stepName = "profile3.Dimensions.AddLength"
13010: dimension8 = profile3.Dimensions.AddLength(line4)
13011: stepName = "profile3.Dimensions.AddLength"
13012: dimension9 = profile3.Dimensions.AddLength(line5)
13013: stepName = "profile3.End"
13014: validation10 = profile3.[End](12)
13015: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13016: stepName = "profile3.Visible"
13017: profile3.Visible = False
13018: stepName = "helpers.BodyVolume"
13019: volume11 = BodyVolume(doc)
13020: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13021: array283 = TypedArray("Profile", New Object() {profile3})
13022: model = doc.Models.AddFiniteExtrudedProtrusion(1, array283, PlaneSide(plane1, 2, 2), 0.01)
13023: stepName = "helpers.CheckFeature"
13024: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13025: stepName = "model.ExtrudedProtrusions.Item"
13026: feature12 = model.ExtrudedProtrusions.Item(1)
13027: stepName = "helpers.EdgeAt"
13028: edge13 = EdgeAt(model, 0.01, 0.0, 0.01, 1)
13029: stepName = "helpers.BodyVolume"
13030: volume15 = BodyVolume(doc)
13031: stepName = "model.Chamfers.AddEqualSetback"
13032: array284 = TypedArray("Edge", New Object() {edge13})
13033: chamfer14 = model.Chamfers.AddEqualSetback(1, array284, 0.001)
13034: stepName = "helpers.CheckFeature"
13035: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
13036: stepName = "helpers.EdgeAt"
13037: edge16 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
13038: stepName = "helpers.BodyVolume"
13039: volume18 = BodyVolume(doc)
13040: stepName = "model.Rounds.Add"
13041: array285 = TypedArray("Edge", New Object() {edge16})
13042: array286 = TypedArray("Double", New Object() {0.002})
13043: round17 = model.Rounds.Add(1, array285, array286)
13044: stepName = "helpers.CheckFeature"
13045: CheckFeature(doc, round17, volume18, "change", "model.Rounds.Add", False)
            Case "X15b"
13047: stepName = "helpers.BasePlane"
13048: plane1 = BasePlane(doc, "XY")
13049: stepName = "doc.ProfileSets.Add"
13050: ps2 = doc.ProfileSets.Add()
13051: stepName = "ps2.Profiles.Add"
13052: profile3 = ps2.Profiles.Add(plane1)
13053: stepName = "profile3.Lines2d.AddBy2Points"
13054: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13055: stepName = "profile3.Lines2d.AddBy2Points"
13056: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13057: stepName = "profile3.Lines2d.AddBy2Points"
13058: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13059: stepName = "profile3.Lines2d.AddBy2Points"
13060: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13061: stepName = "profile3.Relations2d.AddKeypoint"
13062: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13063: stepName = "profile3.Relations2d.AddKeypoint"
13064: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13065: stepName = "profile3.Relations2d.AddKeypoint"
13066: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13067: stepName = "profile3.Relations2d.AddKeypoint"
13068: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13069: stepName = "profile3.Relations2d.AddFix"
13070: profile3.Relations2d.AddFix(line4)
13071: stepName = "profile3.Relations2d.AddFix"
13072: profile3.Relations2d.AddFix(line6)
13073: stepName = "profile3.Dimensions.Constraint"
13074: profile3.Dimensions.Constraint = False
13075: stepName = "profile3.Dimensions.AddLength"
13076: dimension8 = profile3.Dimensions.AddLength(line4)
13077: stepName = "profile3.Dimensions.AddLength"
13078: dimension9 = profile3.Dimensions.AddLength(line5)
13079: stepName = "profile3.End"
13080: validation10 = profile3.[End](12)
13081: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13082: stepName = "profile3.Visible"
13083: profile3.Visible = False
13084: stepName = "helpers.BodyVolume"
13085: volume11 = BodyVolume(doc)
13086: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13087: array287 = TypedArray("Profile", New Object() {profile3})
13088: model = doc.Models.AddFiniteExtrudedProtrusion(1, array287, PlaneSide(plane1, 2, 2), 0.01)
13089: stepName = "helpers.CheckFeature"
13090: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13091: stepName = "model.ExtrudedProtrusions.Item"
13092: feature12 = model.ExtrudedProtrusions.Item(1)
13093: stepName = "helpers.EdgeAt"
13094: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
13095: stepName = "helpers.BodyVolume"
13096: volume15 = BodyVolume(doc)
13097: stepName = "model.Rounds.Add"
13098: array288 = TypedArray("Edge", New Object() {edge13})
13099: array289 = TypedArray("Double", New Object() {0.002})
13100: round14 = model.Rounds.Add(1, array288, array289)
13101: stepName = "helpers.CheckFeature"
13102: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "E01a"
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
13149: stepName = "helpers.BodyVolume"
13150: volume15 = BodyVolume(doc)
13151: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13152: array290 = TypedArray("Profile", New Object() {profile7})
13153: model = doc.Models.AddFiniteExtrudedProtrusion(1, array290, PlaneSide(plane5, 2, 2), 0.01)
13154: stepName = "helpers.CheckFeature"
13155: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13156: stepName = "model.ExtrudedProtrusions.Item"
13157: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01b"
13159: stepName = "helpers.BasePlane"
13160: plane1 = BasePlane(doc, "XY")
13161: stepName = "doc.RefPlanes.AddParallelByDistance"
13162: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13163: stepName = "helpers.BasePlane"
13164: plane3 = BasePlane(doc, "XY")
13165: stepName = "doc.RefPlanes.AddParallelByDistance"
13166: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13167: stepName = "helpers.BasePlane"
13168: plane5 = BasePlane(doc, "XY")
13169: stepName = "doc.ProfileSets.Add"
13170: ps6 = doc.ProfileSets.Add()
13171: stepName = "ps6.Profiles.Add"
13172: profile7 = ps6.Profiles.Add(plane5)
13173: stepName = "profile7.Lines2d.AddBy2Points"
13174: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13175: stepName = "profile7.Lines2d.AddBy2Points"
13176: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13177: stepName = "profile7.Lines2d.AddBy2Points"
13178: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13179: stepName = "profile7.Lines2d.AddBy2Points"
13180: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13181: stepName = "profile7.Relations2d.AddKeypoint"
13182: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13183: stepName = "profile7.Relations2d.AddKeypoint"
13184: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13185: stepName = "profile7.Relations2d.AddKeypoint"
13186: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13187: stepName = "profile7.Relations2d.AddKeypoint"
13188: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13189: stepName = "profile7.Relations2d.AddFix"
13190: profile7.Relations2d.AddFix(line8)
13191: stepName = "profile7.Relations2d.AddFix"
13192: profile7.Relations2d.AddFix(line10)
13193: stepName = "profile7.Dimensions.Constraint"
13194: profile7.Dimensions.Constraint = False
13195: stepName = "profile7.Dimensions.AddLength"
13196: dimension12 = profile7.Dimensions.AddLength(line8)
13197: stepName = "profile7.Dimensions.AddLength"
13198: dimension13 = profile7.Dimensions.AddLength(line9)
13199: stepName = "profile7.End"
13200: validation14 = profile7.[End](12)
13201: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13202: stepName = "profile7.Visible"
13203: profile7.Visible = False
13204: stepName = "helpers.BodyVolume"
13205: volume15 = BodyVolume(doc)
13206: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13207: array291 = TypedArray("Profile", New Object() {profile7})
13208: model = doc.Models.AddFiniteExtrudedProtrusion(1, array291, PlaneSide(plane5, 2, 3), 0.01)
13209: stepName = "helpers.CheckFeature"
13210: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13211: stepName = "model.ExtrudedProtrusions.Item"
13212: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01c"
13214: stepName = "helpers.BasePlane"
13215: plane1 = BasePlane(doc, "XY")
13216: stepName = "doc.RefPlanes.AddParallelByDistance"
13217: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13218: stepName = "helpers.BasePlane"
13219: plane3 = BasePlane(doc, "XY")
13220: stepName = "doc.RefPlanes.AddParallelByDistance"
13221: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13222: stepName = "helpers.BasePlane"
13223: plane5 = BasePlane(doc, "XY")
13224: stepName = "doc.ProfileSets.Add"
13225: ps6 = doc.ProfileSets.Add()
13226: stepName = "ps6.Profiles.Add"
13227: profile7 = ps6.Profiles.Add(plane5)
13228: stepName = "profile7.Lines2d.AddBy2Points"
13229: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13230: stepName = "profile7.Lines2d.AddBy2Points"
13231: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13232: stepName = "profile7.Lines2d.AddBy2Points"
13233: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13234: stepName = "profile7.Lines2d.AddBy2Points"
13235: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13236: stepName = "profile7.Relations2d.AddKeypoint"
13237: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13238: stepName = "profile7.Relations2d.AddKeypoint"
13239: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13240: stepName = "profile7.Relations2d.AddKeypoint"
13241: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13242: stepName = "profile7.Relations2d.AddKeypoint"
13243: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13244: stepName = "profile7.Relations2d.AddFix"
13245: profile7.Relations2d.AddFix(line8)
13246: stepName = "profile7.Relations2d.AddFix"
13247: profile7.Relations2d.AddFix(line10)
13248: stepName = "profile7.Dimensions.Constraint"
13249: profile7.Dimensions.Constraint = False
13250: stepName = "profile7.Dimensions.AddLength"
13251: dimension12 = profile7.Dimensions.AddLength(line8)
13252: stepName = "profile7.Dimensions.AddLength"
13253: dimension13 = profile7.Dimensions.AddLength(line9)
13254: stepName = "profile7.End"
13255: validation14 = profile7.[End](12)
13256: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13257: stepName = "profile7.Visible"
13258: profile7.Visible = False
13259: stepName = "helpers.BodyVolume"
13260: volume15 = BodyVolume(doc)
13261: stepName = "helpers.ExtrudeTwoSided"
13262: model = ExtrudeTwoSided(doc, profile7, 0.01, 0.004)
13263: stepName = "helpers.CheckFeature"
13264: CheckFeature(doc, model, volume15, "add", "two-sided extrusion", True)
13265: stepName = "model.ExtrudedProtrusions.Item"
13266: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01d"
13268: stepName = "helpers.BasePlane"
13269: plane1 = BasePlane(doc, "XY")
13270: stepName = "doc.RefPlanes.AddParallelByDistance"
13271: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13272: stepName = "helpers.BasePlane"
13273: plane3 = BasePlane(doc, "XY")
13274: stepName = "doc.RefPlanes.AddParallelByDistance"
13275: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13276: stepName = "helpers.BasePlane"
13277: plane5 = BasePlane(doc, "XY")
13278: stepName = "doc.ProfileSets.Add"
13279: ps6 = doc.ProfileSets.Add()
13280: stepName = "ps6.Profiles.Add"
13281: profile7 = ps6.Profiles.Add(plane5)
13282: stepName = "profile7.Lines2d.AddBy2Points"
13283: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13284: stepName = "profile7.Lines2d.AddBy2Points"
13285: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13286: stepName = "profile7.Lines2d.AddBy2Points"
13287: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13288: stepName = "profile7.Lines2d.AddBy2Points"
13289: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13290: stepName = "profile7.Relations2d.AddKeypoint"
13291: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13292: stepName = "profile7.Relations2d.AddKeypoint"
13293: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13294: stepName = "profile7.Relations2d.AddKeypoint"
13295: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13296: stepName = "profile7.Relations2d.AddKeypoint"
13297: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13298: stepName = "profile7.Relations2d.AddFix"
13299: profile7.Relations2d.AddFix(line8)
13300: stepName = "profile7.Relations2d.AddFix"
13301: profile7.Relations2d.AddFix(line10)
13302: stepName = "profile7.Dimensions.Constraint"
13303: profile7.Dimensions.Constraint = False
13304: stepName = "profile7.Dimensions.AddLength"
13305: dimension12 = profile7.Dimensions.AddLength(line8)
13306: stepName = "profile7.Dimensions.AddLength"
13307: dimension13 = profile7.Dimensions.AddLength(line9)
13308: stepName = "profile7.End"
13309: validation14 = profile7.[End](12)
13310: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13311: stepName = "profile7.Visible"
13312: profile7.Visible = False
13313: stepName = "helpers.BasePlane"
13314: plane15 = BasePlane(doc, "XY")
13315: stepName = "doc.RefPlanes.AddParallelByDistance"
13316: plane16 = doc.RefPlanes.AddParallelByDistance(plane15, 0.012, PlaneSide(plane15, 2, 2))
13317: stepName = "helpers.BodyVolume"
13318: volume17 = BodyVolume(doc)
13319: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13320: array292 = TypedArray("Profile", New Object() {profile7})
13321: model = doc.Models.AddFiniteExtrudedProtrusion(1, array292, PlaneSide(plane5, 2, 2), 0.01, System.Reflection.Missing.Value, System.Reflection.Missing.Value, plane5, plane16)
13322: stepName = "helpers.CheckFeature"
13323: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13324: stepName = "model.ExtrudedProtrusions.Item"
13325: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "E01e"
13327: stepName = "helpers.BasePlane"
13328: plane1 = BasePlane(doc, "XY")
13329: stepName = "doc.RefPlanes.AddParallelByDistance"
13330: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13331: stepName = "helpers.BasePlane"
13332: plane3 = BasePlane(doc, "XY")
13333: stepName = "doc.RefPlanes.AddParallelByDistance"
13334: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13335: stepName = "helpers.BasePlane"
13336: plane5 = BasePlane(doc, "XY")
13337: stepName = "doc.ProfileSets.Add"
13338: ps6 = doc.ProfileSets.Add()
13339: stepName = "ps6.Profiles.Add"
13340: profile7 = ps6.Profiles.Add(plane5)
13341: stepName = "profile7.Lines2d.AddBy2Points"
13342: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13343: stepName = "profile7.Lines2d.AddBy2Points"
13344: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13345: stepName = "profile7.Lines2d.AddBy2Points"
13346: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13347: stepName = "profile7.Lines2d.AddBy2Points"
13348: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13349: stepName = "profile7.Relations2d.AddKeypoint"
13350: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13351: stepName = "profile7.Relations2d.AddKeypoint"
13352: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13353: stepName = "profile7.Relations2d.AddKeypoint"
13354: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13355: stepName = "profile7.Relations2d.AddKeypoint"
13356: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13357: stepName = "profile7.Relations2d.AddFix"
13358: profile7.Relations2d.AddFix(line8)
13359: stepName = "profile7.Relations2d.AddFix"
13360: profile7.Relations2d.AddFix(line10)
13361: stepName = "profile7.Dimensions.Constraint"
13362: profile7.Dimensions.Constraint = False
13363: stepName = "profile7.Dimensions.AddLength"
13364: dimension12 = profile7.Dimensions.AddLength(line8)
13365: stepName = "profile7.Dimensions.AddLength"
13366: dimension13 = profile7.Dimensions.AddLength(line9)
13367: stepName = "profile7.End"
13368: validation14 = profile7.[End](12)
13369: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13370: stepName = "profile7.Visible"
13371: profile7.Visible = False
13372: stepName = "helpers.BasePlane"
13373: plane15 = BasePlane(doc, "XY")
13374: stepName = "doc.RefPlanes.AddParallelByDistance"
13375: plane16 = doc.RefPlanes.AddParallelByDistance(plane15, 0.012, PlaneSide(plane15, 2, 2))
13376: stepName = "helpers.BasePlane"
13377: plane17 = BasePlane(doc, "XY")
13378: stepName = "doc.RefPlanes.AddParallelByDistance"
13379: plane18 = doc.RefPlanes.AddParallelByDistance(plane17, 0.003, PlaneSide(plane17, 2, 1))
13380: stepName = "helpers.BodyVolume"
13381: volume19 = BodyVolume(doc)
13382: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13383: array293 = TypedArray("Profile", New Object() {profile7})
13384: model = doc.Models.AddFiniteExtrudedProtrusion(1, array293, PlaneSide(plane5, 2, 2), 0.01, System.Reflection.Missing.Value, System.Reflection.Missing.Value, plane18, plane16)
13385: stepName = "helpers.CheckFeature"
13386: CheckFeature(doc, model, volume19, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13387: stepName = "model.ExtrudedProtrusions.Item"
13388: feature20 = model.ExtrudedProtrusions.Item(1)
            Case "E01f"
13390: stepName = "helpers.BasePlane"
13391: plane1 = BasePlane(doc, "XY")
13392: stepName = "doc.RefPlanes.AddParallelByDistance"
13393: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
13394: stepName = "helpers.BasePlane"
13395: plane3 = BasePlane(doc, "XY")
13396: stepName = "doc.RefPlanes.AddParallelByDistance"
13397: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
13398: stepName = "helpers.BasePlane"
13399: plane5 = BasePlane(doc, "XY")
13400: stepName = "doc.ProfileSets.Add"
13401: ps6 = doc.ProfileSets.Add()
13402: stepName = "ps6.Profiles.Add"
13403: profile7 = ps6.Profiles.Add(plane5)
13404: stepName = "profile7.Lines2d.AddBy2Points"
13405: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
13406: stepName = "profile7.Lines2d.AddBy2Points"
13407: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
13408: stepName = "profile7.Lines2d.AddBy2Points"
13409: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
13410: stepName = "profile7.Lines2d.AddBy2Points"
13411: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
13412: stepName = "profile7.Relations2d.AddKeypoint"
13413: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
13414: stepName = "profile7.Relations2d.AddKeypoint"
13415: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
13416: stepName = "profile7.Relations2d.AddKeypoint"
13417: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
13418: stepName = "profile7.Relations2d.AddKeypoint"
13419: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
13420: stepName = "profile7.Relations2d.AddFix"
13421: profile7.Relations2d.AddFix(line8)
13422: stepName = "profile7.Relations2d.AddFix"
13423: profile7.Relations2d.AddFix(line10)
13424: stepName = "profile7.Dimensions.Constraint"
13425: profile7.Dimensions.Constraint = False
13426: stepName = "profile7.Dimensions.AddLength"
13427: dimension12 = profile7.Dimensions.AddLength(line8)
13428: stepName = "profile7.Dimensions.AddLength"
13429: dimension13 = profile7.Dimensions.AddLength(line9)
13430: stepName = "profile7.End"
13431: validation14 = profile7.[End](12)
13432: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
13433: stepName = "profile7.Visible"
13434: profile7.Visible = False
13435: stepName = "helpers.BodyVolume"
13436: volume15 = BodyVolume(doc)
13437: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13438: array294 = TypedArray("Profile", New Object() {profile7})
13439: model = doc.Models.AddFiniteExtrudedProtrusion(1, array294, PlaneSide(plane5, 2, 2), 0.01)
13440: stepName = "helpers.CheckFeature"
13441: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13442: stepName = "model.ExtrudedProtrusions.Item"
13443: feature16 = model.ExtrudedProtrusions.Item(1)
13444: stepName = "helpers.BodyVolume"
13445: volume17 = BodyVolume(doc)
13446: stepName = "helpers.TaperExtrusion"
13447: TaperExtrusion(doc, feature16, 0.08726646259971647, True)
13448: stepName = "helpers.CheckFeature"
13449: CheckFeature(doc, model, volume17, "change", "taper", True)
            Case "E02a"
13451: stepName = "helpers.BasePlane"
13452: plane1 = BasePlane(doc, "XY")
13453: stepName = "doc.ProfileSets.Add"
13454: ps2 = doc.ProfileSets.Add()
13455: stepName = "ps2.Profiles.Add"
13456: profile3 = ps2.Profiles.Add(plane1)
13457: stepName = "profile3.Lines2d.AddBy2Points"
13458: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13459: stepName = "profile3.Lines2d.AddBy2Points"
13460: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13461: stepName = "profile3.Lines2d.AddBy2Points"
13462: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13463: stepName = "profile3.Lines2d.AddBy2Points"
13464: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13465: stepName = "profile3.Relations2d.AddKeypoint"
13466: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13467: stepName = "profile3.Relations2d.AddKeypoint"
13468: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13469: stepName = "profile3.Relations2d.AddKeypoint"
13470: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13471: stepName = "profile3.Relations2d.AddKeypoint"
13472: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13473: stepName = "profile3.Relations2d.AddFix"
13474: profile3.Relations2d.AddFix(line4)
13475: stepName = "profile3.Relations2d.AddFix"
13476: profile3.Relations2d.AddFix(line6)
13477: stepName = "profile3.Dimensions.Constraint"
13478: profile3.Dimensions.Constraint = False
13479: stepName = "profile3.Dimensions.AddLength"
13480: dimension8 = profile3.Dimensions.AddLength(line4)
13481: stepName = "profile3.Dimensions.AddLength"
13482: dimension9 = profile3.Dimensions.AddLength(line5)
13483: stepName = "profile3.End"
13484: validation10 = profile3.[End](12)
13485: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13486: stepName = "profile3.Visible"
13487: profile3.Visible = False
13488: stepName = "helpers.BodyVolume"
13489: volume11 = BodyVolume(doc)
13490: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13491: array295 = TypedArray("Profile", New Object() {profile3})
13492: model = doc.Models.AddFiniteExtrudedProtrusion(1, array295, PlaneSide(plane1, 2, 2), 0.01)
13493: stepName = "helpers.CheckFeature"
13494: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13495: stepName = "model.ExtrudedProtrusions.Item"
13496: feature12 = model.ExtrudedProtrusions.Item(1)
13497: stepName = "helpers.BasePlane"
13498: plane13 = BasePlane(doc, "XY")
13499: stepName = "doc.ProfileSets.Add"
13500: ps14 = doc.ProfileSets.Add()
13501: stepName = "ps14.Profiles.Add"
13502: profile15 = ps14.Profiles.Add(plane13)
13503: stepName = "profile15.Circles2d.AddByCenterRadius"
13504: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13505: stepName = "profile15.Relations2d.AddFix"
13506: profile15.Relations2d.AddFix(circle16)
13507: stepName = "profile15.Dimensions.Constraint"
13508: profile15.Dimensions.Constraint = False
13509: stepName = "profile15.Dimensions.AddCircularDiameter"
13510: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13511: stepName = "profile15.End"
13512: validation18 = profile15.[End](12)
13513: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13514: stepName = "profile15.Visible"
13515: profile15.Visible = False
13516: stepName = "helpers.NewBody"
13517: NewBody(doc, "Body3")
13518: stepName = "helpers.BodyVolume"
13519: volume19 = BodyVolume(doc)
13520: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13521: array296 = TypedArray("Profile", New Object() {profile15})
13522: model = doc.Models.AddFiniteExtrudedProtrusion(1, array296, PlaneSide(plane13, 2, 2), 0.015)
13523: stepName = "helpers.CheckFeature"
13524: CheckFeature(doc, model, volume19, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
            Case "E02b"
13526: stepName = "helpers.BasePlane"
13527: plane1 = BasePlane(doc, "XY")
13528: stepName = "doc.ProfileSets.Add"
13529: ps2 = doc.ProfileSets.Add()
13530: stepName = "ps2.Profiles.Add"
13531: profile3 = ps2.Profiles.Add(plane1)
13532: stepName = "profile3.Lines2d.AddBy2Points"
13533: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13534: stepName = "profile3.Lines2d.AddBy2Points"
13535: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13536: stepName = "profile3.Lines2d.AddBy2Points"
13537: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13538: stepName = "profile3.Lines2d.AddBy2Points"
13539: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13540: stepName = "profile3.Relations2d.AddKeypoint"
13541: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13542: stepName = "profile3.Relations2d.AddKeypoint"
13543: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13544: stepName = "profile3.Relations2d.AddKeypoint"
13545: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13546: stepName = "profile3.Relations2d.AddKeypoint"
13547: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13548: stepName = "profile3.Relations2d.AddFix"
13549: profile3.Relations2d.AddFix(line4)
13550: stepName = "profile3.Relations2d.AddFix"
13551: profile3.Relations2d.AddFix(line6)
13552: stepName = "profile3.Dimensions.Constraint"
13553: profile3.Dimensions.Constraint = False
13554: stepName = "profile3.Dimensions.AddLength"
13555: dimension8 = profile3.Dimensions.AddLength(line4)
13556: stepName = "profile3.Dimensions.AddLength"
13557: dimension9 = profile3.Dimensions.AddLength(line5)
13558: stepName = "profile3.End"
13559: validation10 = profile3.[End](12)
13560: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13561: stepName = "profile3.Visible"
13562: profile3.Visible = False
13563: stepName = "helpers.BodyVolume"
13564: volume11 = BodyVolume(doc)
13565: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13566: array297 = TypedArray("Profile", New Object() {profile3})
13567: model = doc.Models.AddFiniteExtrudedProtrusion(1, array297, PlaneSide(plane1, 2, 2), 0.01)
13568: stepName = "helpers.CheckFeature"
13569: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13570: stepName = "model.ExtrudedProtrusions.Item"
13571: feature12 = model.ExtrudedProtrusions.Item(1)
13572: stepName = "helpers.BasePlane"
13573: plane13 = BasePlane(doc, "XY")
13574: stepName = "doc.ProfileSets.Add"
13575: ps14 = doc.ProfileSets.Add()
13576: stepName = "ps14.Profiles.Add"
13577: profile15 = ps14.Profiles.Add(plane13)
13578: stepName = "profile15.Circles2d.AddByCenterRadius"
13579: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13580: stepName = "profile15.Relations2d.AddFix"
13581: profile15.Relations2d.AddFix(circle16)
13582: stepName = "profile15.Dimensions.Constraint"
13583: profile15.Dimensions.Constraint = False
13584: stepName = "profile15.Dimensions.AddCircularDiameter"
13585: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13586: stepName = "profile15.End"
13587: validation18 = profile15.[End](12)
13588: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13589: stepName = "profile15.Visible"
13590: profile15.Visible = False
13591: stepName = "helpers.BodyVolume"
13592: volume20 = BodyVolume(doc)
13593: stepName = "model.ExtrudedProtrusions.AddFinite"
13594: feature19 = model.ExtrudedProtrusions.AddFinite(profile15, 1, PlaneSide(plane13, 2, 2), 0.015)
13595: stepName = "helpers.CheckFeature"
13596: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "E02c"
13598: stepName = "helpers.BasePlane"
13599: plane1 = BasePlane(doc, "XY")
13600: stepName = "doc.ProfileSets.Add"
13601: ps2 = doc.ProfileSets.Add()
13602: stepName = "ps2.Profiles.Add"
13603: profile3 = ps2.Profiles.Add(plane1)
13604: stepName = "profile3.Lines2d.AddBy2Points"
13605: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13606: stepName = "profile3.Lines2d.AddBy2Points"
13607: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13608: stepName = "profile3.Lines2d.AddBy2Points"
13609: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13610: stepName = "profile3.Lines2d.AddBy2Points"
13611: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13612: stepName = "profile3.Relations2d.AddKeypoint"
13613: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13614: stepName = "profile3.Relations2d.AddKeypoint"
13615: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13616: stepName = "profile3.Relations2d.AddKeypoint"
13617: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13618: stepName = "profile3.Relations2d.AddKeypoint"
13619: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13620: stepName = "profile3.Relations2d.AddFix"
13621: profile3.Relations2d.AddFix(line4)
13622: stepName = "profile3.Relations2d.AddFix"
13623: profile3.Relations2d.AddFix(line6)
13624: stepName = "profile3.Dimensions.Constraint"
13625: profile3.Dimensions.Constraint = False
13626: stepName = "profile3.Dimensions.AddLength"
13627: dimension8 = profile3.Dimensions.AddLength(line4)
13628: stepName = "profile3.Dimensions.AddLength"
13629: dimension9 = profile3.Dimensions.AddLength(line5)
13630: stepName = "profile3.End"
13631: validation10 = profile3.[End](12)
13632: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13633: stepName = "profile3.Visible"
13634: profile3.Visible = False
13635: stepName = "helpers.BodyVolume"
13636: volume11 = BodyVolume(doc)
13637: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13638: array298 = TypedArray("Profile", New Object() {profile3})
13639: model = doc.Models.AddFiniteExtrudedProtrusion(1, array298, PlaneSide(plane1, 2, 2), 0.01)
13640: stepName = "helpers.CheckFeature"
13641: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13642: stepName = "model.ExtrudedProtrusions.Item"
13643: feature12 = model.ExtrudedProtrusions.Item(1)
13644: stepName = "helpers.BasePlane"
13645: plane13 = BasePlane(doc, "XY")
13646: stepName = "doc.ProfileSets.Add"
13647: ps14 = doc.ProfileSets.Add()
13648: stepName = "ps14.Profiles.Add"
13649: profile15 = ps14.Profiles.Add(plane13)
13650: stepName = "profile15.Circles2d.AddByCenterRadius"
13651: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13652: stepName = "profile15.Relations2d.AddFix"
13653: profile15.Relations2d.AddFix(circle16)
13654: stepName = "profile15.Dimensions.Constraint"
13655: profile15.Dimensions.Constraint = False
13656: stepName = "profile15.Dimensions.AddCircularDiameter"
13657: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13658: stepName = "profile15.End"
13659: validation18 = profile15.[End](12)
13660: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13661: stepName = "profile15.Visible"
13662: profile15.Visible = False
13663: stepName = "helpers.BodyVolume"
13664: volume20 = BodyVolume(doc)
13665: stepName = "model.ExtrudedCutouts.AddFinite"
13666: feature19 = model.ExtrudedCutouts.AddFinite(profile15, 1, PlaneSide(plane13, 2, 2), 0.015)
13667: stepName = "helpers.CheckFeature"
13668: CheckFeature(doc, feature19, volume20, "change", "model.ExtrudedCutouts.AddFinite", False)
            Case "E02d"
13670: stepName = "helpers.BasePlane"
13671: plane1 = BasePlane(doc, "XY")
13672: stepName = "doc.ProfileSets.Add"
13673: ps2 = doc.ProfileSets.Add()
13674: stepName = "ps2.Profiles.Add"
13675: profile3 = ps2.Profiles.Add(plane1)
13676: stepName = "profile3.Lines2d.AddBy2Points"
13677: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13678: stepName = "profile3.Lines2d.AddBy2Points"
13679: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13680: stepName = "profile3.Lines2d.AddBy2Points"
13681: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13682: stepName = "profile3.Lines2d.AddBy2Points"
13683: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13684: stepName = "profile3.Relations2d.AddKeypoint"
13685: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13686: stepName = "profile3.Relations2d.AddKeypoint"
13687: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13688: stepName = "profile3.Relations2d.AddKeypoint"
13689: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13690: stepName = "profile3.Relations2d.AddKeypoint"
13691: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13692: stepName = "profile3.Relations2d.AddFix"
13693: profile3.Relations2d.AddFix(line4)
13694: stepName = "profile3.Relations2d.AddFix"
13695: profile3.Relations2d.AddFix(line6)
13696: stepName = "profile3.Dimensions.Constraint"
13697: profile3.Dimensions.Constraint = False
13698: stepName = "profile3.Dimensions.AddLength"
13699: dimension8 = profile3.Dimensions.AddLength(line4)
13700: stepName = "profile3.Dimensions.AddLength"
13701: dimension9 = profile3.Dimensions.AddLength(line5)
13702: stepName = "profile3.End"
13703: validation10 = profile3.[End](12)
13704: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13705: stepName = "profile3.Visible"
13706: profile3.Visible = False
13707: stepName = "helpers.BodyVolume"
13708: volume11 = BodyVolume(doc)
13709: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13710: array299 = TypedArray("Profile", New Object() {profile3})
13711: model = doc.Models.AddFiniteExtrudedProtrusion(1, array299, PlaneSide(plane1, 2, 2), 0.01)
13712: stepName = "helpers.CheckFeature"
13713: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13714: stepName = "model.ExtrudedProtrusions.Item"
13715: feature12 = model.ExtrudedProtrusions.Item(1)
13716: stepName = "helpers.BasePlane"
13717: plane13 = BasePlane(doc, "XY")
13718: stepName = "doc.ProfileSets.Add"
13719: ps14 = doc.ProfileSets.Add()
13720: stepName = "ps14.Profiles.Add"
13721: profile15 = ps14.Profiles.Add(plane13)
13722: stepName = "profile15.Circles2d.AddByCenterRadius"
13723: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13724: stepName = "profile15.Relations2d.AddFix"
13725: profile15.Relations2d.AddFix(circle16)
13726: stepName = "profile15.Dimensions.Constraint"
13727: profile15.Dimensions.Constraint = False
13728: stepName = "profile15.Dimensions.AddCircularDiameter"
13729: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13730: stepName = "profile15.End"
13731: validation18 = profile15.[End](12)
13732: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13733: stepName = "profile15.Visible"
13734: profile15.Visible = False
13735: stepName = "helpers.NewBody"
13736: NewBody(doc, "Body3")
13737: stepName = "helpers.BodyVolume"
13738: volume19 = BodyVolume(doc)
13739: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13740: array300 = TypedArray("Profile", New Object() {profile15})
13741: model = doc.Models.AddFiniteExtrudedProtrusion(1, array300, PlaneSide(plane13, 2, 2), 0.015)
13742: stepName = "helpers.CheckFeature"
13743: CheckFeature(doc, model, volume19, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13744: stepName = "helpers.BodyVolume"
13745: volume20 = BodyVolume(doc)
13746: stepName = "helpers.IntersectBodies"
13747: IntersectBodies(doc, 1, 2)
13748: stepName = "helpers.CheckFeature"
13749: CheckFeature(doc, model, volume20, "change", "intersect", True)
            Case "E02e"
13751: stepName = "helpers.BasePlane"
13752: plane1 = BasePlane(doc, "XY")
13753: stepName = "doc.ProfileSets.Add"
13754: ps2 = doc.ProfileSets.Add()
13755: stepName = "ps2.Profiles.Add"
13756: profile3 = ps2.Profiles.Add(plane1)
13757: stepName = "profile3.Lines2d.AddBy2Points"
13758: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13759: stepName = "profile3.Lines2d.AddBy2Points"
13760: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13761: stepName = "profile3.Lines2d.AddBy2Points"
13762: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13763: stepName = "profile3.Lines2d.AddBy2Points"
13764: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13765: stepName = "profile3.Relations2d.AddKeypoint"
13766: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13767: stepName = "profile3.Relations2d.AddKeypoint"
13768: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13769: stepName = "profile3.Relations2d.AddKeypoint"
13770: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13771: stepName = "profile3.Relations2d.AddKeypoint"
13772: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13773: stepName = "profile3.Relations2d.AddFix"
13774: profile3.Relations2d.AddFix(line4)
13775: stepName = "profile3.Relations2d.AddFix"
13776: profile3.Relations2d.AddFix(line6)
13777: stepName = "profile3.Dimensions.Constraint"
13778: profile3.Dimensions.Constraint = False
13779: stepName = "profile3.Dimensions.AddLength"
13780: dimension8 = profile3.Dimensions.AddLength(line4)
13781: stepName = "profile3.Dimensions.AddLength"
13782: dimension9 = profile3.Dimensions.AddLength(line5)
13783: stepName = "profile3.End"
13784: validation10 = profile3.[End](12)
13785: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13786: stepName = "profile3.Visible"
13787: profile3.Visible = False
13788: stepName = "helpers.BodyVolume"
13789: volume11 = BodyVolume(doc)
13790: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13791: array301 = TypedArray("Profile", New Object() {profile3})
13792: model = doc.Models.AddFiniteExtrudedProtrusion(1, array301, PlaneSide(plane1, 2, 2), 0.01)
13793: stepName = "helpers.CheckFeature"
13794: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13795: stepName = "model.ExtrudedProtrusions.Item"
13796: feature12 = model.ExtrudedProtrusions.Item(1)
13797: stepName = "helpers.BasePlane"
13798: plane13 = BasePlane(doc, "XY")
13799: stepName = "doc.ProfileSets.Add"
13800: ps14 = doc.ProfileSets.Add()
13801: stepName = "ps14.Profiles.Add"
13802: profile15 = ps14.Profiles.Add(plane13)
13803: stepName = "profile15.Circles2d.AddByCenterRadius"
13804: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
13805: stepName = "profile15.Relations2d.AddFix"
13806: profile15.Relations2d.AddFix(circle16)
13807: stepName = "profile15.Dimensions.Constraint"
13808: profile15.Dimensions.Constraint = False
13809: stepName = "profile15.Dimensions.AddCircularDiameter"
13810: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
13811: stepName = "profile15.End"
13812: validation18 = profile15.[End](12)
13813: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
13814: stepName = "profile15.Visible"
13815: profile15.Visible = False
13816: stepName = "helpers.BodyVolume"
13817: volume20 = BodyVolume(doc)
13818: stepName = "model.ExtrudedCutouts.AddThroughAll"
13819: feature19 = model.ExtrudedCutouts.AddThroughAll(profile15, 1, PlaneSide(plane13, 2, 2))
13820: stepName = "helpers.CheckFeature"
13821: CheckFeature(doc, feature19, volume20, "change", "model.ExtrudedCutouts.AddThroughAll", False)
            Case "E03a"
13823: stepName = "helpers.BasePlane"
13824: plane1 = BasePlane(doc, "XY")
13825: stepName = "doc.ProfileSets.Add"
13826: ps2 = doc.ProfileSets.Add()
13827: stepName = "ps2.Profiles.Add"
13828: profile3 = ps2.Profiles.Add(plane1)
13829: stepName = "profile3.Lines2d.AddBy2Points"
13830: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
13831: stepName = "profile3.Lines2d.AddBy2Points"
13832: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
13833: stepName = "profile3.Lines2d.AddBy2Points"
13834: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
13835: stepName = "profile3.Lines2d.AddBy2Points"
13836: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
13837: stepName = "profile3.Relations2d.AddKeypoint"
13838: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13839: stepName = "profile3.Relations2d.AddKeypoint"
13840: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13841: stepName = "profile3.Relations2d.AddKeypoint"
13842: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13843: stepName = "profile3.Relations2d.AddKeypoint"
13844: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13845: stepName = "profile3.Relations2d.AddFix"
13846: profile3.Relations2d.AddFix(line4)
13847: stepName = "profile3.Relations2d.AddFix"
13848: profile3.Relations2d.AddFix(line6)
13849: stepName = "profile3.Dimensions.Constraint"
13850: profile3.Dimensions.Constraint = False
13851: stepName = "profile3.Dimensions.AddLength"
13852: dimension8 = profile3.Dimensions.AddLength(line4)
13853: stepName = "profile3.Dimensions.AddLength"
13854: dimension9 = profile3.Dimensions.AddLength(line5)
13855: stepName = "profile3.End"
13856: validation10 = profile3.[End](12)
13857: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13858: stepName = "profile3.Visible"
13859: profile3.Visible = False
13860: stepName = "helpers.BodyVolume"
13861: volume11 = BodyVolume(doc)
13862: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13863: array302 = TypedArray("Profile", New Object() {profile3})
13864: model = doc.Models.AddFiniteExtrudedProtrusion(1, array302, PlaneSide(plane1, 2, 2), 0.01)
13865: stepName = "helpers.CheckFeature"
13866: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13867: stepName = "model.ExtrudedProtrusions.Item"
13868: feature12 = model.ExtrudedProtrusions.Item(1)
13869: stepName = "helpers.BasePlane"
13870: plane13 = BasePlane(doc, "YZ")
13871: stepName = "doc.RefPlanes.AddParallelByDistance"
13872: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
13873: stepName = "helpers.BasePlane"
13874: plane15 = BasePlane(doc, "YZ")
13875: stepName = "doc.RefPlanes.AddParallelByDistance"
13876: plane16 = doc.RefPlanes.AddParallelByDistance(plane15, 0.03, PlaneSide(plane15, 0, 2))
13877: stepName = "helpers.SplitBody"
13878: SplitBody(doc, model, plane16)
            Case "E03b"
13880: stepName = "helpers.BasePlane"
13881: plane1 = BasePlane(doc, "XY")
13882: stepName = "doc.ProfileSets.Add"
13883: ps2 = doc.ProfileSets.Add()
13884: stepName = "ps2.Profiles.Add"
13885: profile3 = ps2.Profiles.Add(plane1)
13886: stepName = "profile3.Lines2d.AddBy2Points"
13887: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
13888: stepName = "profile3.Lines2d.AddBy2Points"
13889: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
13890: stepName = "profile3.Lines2d.AddBy2Points"
13891: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
13892: stepName = "profile3.Lines2d.AddBy2Points"
13893: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
13894: stepName = "profile3.Relations2d.AddKeypoint"
13895: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13896: stepName = "profile3.Relations2d.AddKeypoint"
13897: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13898: stepName = "profile3.Relations2d.AddKeypoint"
13899: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13900: stepName = "profile3.Relations2d.AddKeypoint"
13901: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13902: stepName = "profile3.Relations2d.AddFix"
13903: profile3.Relations2d.AddFix(line4)
13904: stepName = "profile3.Relations2d.AddFix"
13905: profile3.Relations2d.AddFix(line6)
13906: stepName = "profile3.Dimensions.Constraint"
13907: profile3.Dimensions.Constraint = False
13908: stepName = "profile3.Dimensions.AddLength"
13909: dimension8 = profile3.Dimensions.AddLength(line4)
13910: stepName = "profile3.Dimensions.AddLength"
13911: dimension9 = profile3.Dimensions.AddLength(line5)
13912: stepName = "profile3.End"
13913: validation10 = profile3.[End](12)
13914: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13915: stepName = "profile3.Visible"
13916: profile3.Visible = False
13917: stepName = "helpers.BodyVolume"
13918: volume11 = BodyVolume(doc)
13919: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13920: array303 = TypedArray("Profile", New Object() {profile3})
13921: model = doc.Models.AddFiniteExtrudedProtrusion(1, array303, PlaneSide(plane1, 2, 2), 0.01)
13922: stepName = "helpers.CheckFeature"
13923: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13924: stepName = "model.ExtrudedProtrusions.Item"
13925: feature12 = model.ExtrudedProtrusions.Item(1)
13926: stepName = "helpers.BasePlane"
13927: plane13 = BasePlane(doc, "YZ")
13928: stepName = "doc.RefPlanes.AddParallelByDistance"
13929: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
13930: stepName = "helpers.BodyVolume"
13931: volume15 = BodyVolume(doc)
13932: stepName = "helpers.BasePlane"
13933: plane16 = BasePlane(doc, "YZ")
13934: stepName = "doc.RefPlanes.AddParallelByDistance"
13935: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 0, 2))
13936: stepName = "helpers.TrimBody"
13937: TrimBody(model, plane17, 5)
13938: stepName = "helpers.CheckFeature"
13939: CheckFeature(doc, model, volume15, "change", "trim", True)
            Case "E03c"
13941: stepName = "helpers.BasePlane"
13942: plane1 = BasePlane(doc, "XY")
13943: stepName = "doc.ProfileSets.Add"
13944: ps2 = doc.ProfileSets.Add()
13945: stepName = "ps2.Profiles.Add"
13946: profile3 = ps2.Profiles.Add(plane1)
13947: stepName = "profile3.Lines2d.AddBy2Points"
13948: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
13949: stepName = "profile3.Lines2d.AddBy2Points"
13950: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
13951: stepName = "profile3.Lines2d.AddBy2Points"
13952: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
13953: stepName = "profile3.Lines2d.AddBy2Points"
13954: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
13955: stepName = "profile3.Relations2d.AddKeypoint"
13956: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13957: stepName = "profile3.Relations2d.AddKeypoint"
13958: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13959: stepName = "profile3.Relations2d.AddKeypoint"
13960: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13961: stepName = "profile3.Relations2d.AddKeypoint"
13962: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13963: stepName = "profile3.Relations2d.AddFix"
13964: profile3.Relations2d.AddFix(line4)
13965: stepName = "profile3.Relations2d.AddFix"
13966: profile3.Relations2d.AddFix(line6)
13967: stepName = "profile3.Dimensions.Constraint"
13968: profile3.Dimensions.Constraint = False
13969: stepName = "profile3.Dimensions.AddLength"
13970: dimension8 = profile3.Dimensions.AddLength(line4)
13971: stepName = "profile3.Dimensions.AddLength"
13972: dimension9 = profile3.Dimensions.AddLength(line5)
13973: stepName = "profile3.End"
13974: validation10 = profile3.[End](12)
13975: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13976: stepName = "profile3.Visible"
13977: profile3.Visible = False
13978: stepName = "helpers.BodyVolume"
13979: volume11 = BodyVolume(doc)
13980: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13981: array304 = TypedArray("Profile", New Object() {profile3})
13982: model = doc.Models.AddFiniteExtrudedProtrusion(1, array304, PlaneSide(plane1, 2, 2), 0.01)
13983: stepName = "helpers.CheckFeature"
13984: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13985: stepName = "model.ExtrudedProtrusions.Item"
13986: feature12 = model.ExtrudedProtrusions.Item(1)
13987: stepName = "helpers.BasePlane"
13988: plane13 = BasePlane(doc, "YZ")
13989: stepName = "doc.RefPlanes.AddParallelByDistance"
13990: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
13991: stepName = "helpers.BodyVolume"
13992: volume15 = BodyVolume(doc)
13993: stepName = "helpers.BasePlane"
13994: plane16 = BasePlane(doc, "YZ")
13995: stepName = "doc.RefPlanes.AddParallelByDistance"
13996: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 0, 2))
13997: stepName = "helpers.TrimBody"
13998: TrimBody(model, plane17, 4)
13999: stepName = "helpers.CheckFeature"
14000: CheckFeature(doc, model, volume15, "change", "trim", True)
            Case "E03d"
14002: stepName = "helpers.BasePlane"
14003: plane1 = BasePlane(doc, "XY")
14004: stepName = "doc.ProfileSets.Add"
14005: ps2 = doc.ProfileSets.Add()
14006: stepName = "ps2.Profiles.Add"
14007: profile3 = ps2.Profiles.Add(plane1)
14008: stepName = "profile3.Lines2d.AddBy2Points"
14009: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
14010: stepName = "profile3.Lines2d.AddBy2Points"
14011: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
14012: stepName = "profile3.Lines2d.AddBy2Points"
14013: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
14014: stepName = "profile3.Lines2d.AddBy2Points"
14015: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
14016: stepName = "profile3.Relations2d.AddKeypoint"
14017: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14018: stepName = "profile3.Relations2d.AddKeypoint"
14019: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14020: stepName = "profile3.Relations2d.AddKeypoint"
14021: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14022: stepName = "profile3.Relations2d.AddKeypoint"
14023: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14024: stepName = "profile3.Relations2d.AddFix"
14025: profile3.Relations2d.AddFix(line4)
14026: stepName = "profile3.Relations2d.AddFix"
14027: profile3.Relations2d.AddFix(line6)
14028: stepName = "profile3.Dimensions.Constraint"
14029: profile3.Dimensions.Constraint = False
14030: stepName = "profile3.Dimensions.AddLength"
14031: dimension8 = profile3.Dimensions.AddLength(line4)
14032: stepName = "profile3.Dimensions.AddLength"
14033: dimension9 = profile3.Dimensions.AddLength(line5)
14034: stepName = "profile3.End"
14035: validation10 = profile3.[End](12)
14036: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14037: stepName = "profile3.Visible"
14038: profile3.Visible = False
14039: stepName = "helpers.BodyVolume"
14040: volume11 = BodyVolume(doc)
14041: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14042: array305 = TypedArray("Profile", New Object() {profile3})
14043: model = doc.Models.AddFiniteExtrudedProtrusion(1, array305, PlaneSide(plane1, 2, 2), 0.01)
14044: stepName = "helpers.CheckFeature"
14045: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14046: stepName = "model.ExtrudedProtrusions.Item"
14047: feature12 = model.ExtrudedProtrusions.Item(1)
14048: stepName = "helpers.BasePlane"
14049: plane13 = BasePlane(doc, "YZ")
14050: stepName = "doc.RefPlanes.AddParallelByDistance"
14051: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
14052: stepName = "helpers.FaceAt"
14053: face15 = FaceAt(model, 0.05, 0.03, 0.01, 0, 0, 1)
14054: stepName = "helpers.BasePlane"
14055: plane16 = BasePlane(doc, "YZ")
14056: stepName = "doc.RefPlanes.AddParallelByDistance"
14057: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 0, 2))
14058: stepName = "helpers.SplitFaceBy"
14059: SplitFaceBy(model, face15, plane17)
            Case "E03e"
14061: stepName = "helpers.BasePlane"
14062: plane1 = BasePlane(doc, "XY")
14063: stepName = "doc.ProfileSets.Add"
14064: ps2 = doc.ProfileSets.Add()
14065: stepName = "ps2.Profiles.Add"
14066: profile3 = ps2.Profiles.Add(plane1)
14067: stepName = "profile3.Lines2d.AddBy2Points"
14068: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
14069: stepName = "profile3.Lines2d.AddBy2Points"
14070: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
14071: stepName = "profile3.Lines2d.AddBy2Points"
14072: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
14073: stepName = "profile3.Lines2d.AddBy2Points"
14074: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
14075: stepName = "profile3.Relations2d.AddKeypoint"
14076: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14077: stepName = "profile3.Relations2d.AddKeypoint"
14078: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14079: stepName = "profile3.Relations2d.AddKeypoint"
14080: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14081: stepName = "profile3.Relations2d.AddKeypoint"
14082: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14083: stepName = "profile3.Relations2d.AddFix"
14084: profile3.Relations2d.AddFix(line4)
14085: stepName = "profile3.Relations2d.AddFix"
14086: profile3.Relations2d.AddFix(line6)
14087: stepName = "profile3.Dimensions.Constraint"
14088: profile3.Dimensions.Constraint = False
14089: stepName = "profile3.Dimensions.AddLength"
14090: dimension8 = profile3.Dimensions.AddLength(line4)
14091: stepName = "profile3.Dimensions.AddLength"
14092: dimension9 = profile3.Dimensions.AddLength(line5)
14093: stepName = "profile3.End"
14094: validation10 = profile3.[End](12)
14095: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14096: stepName = "profile3.Visible"
14097: profile3.Visible = False
14098: stepName = "helpers.BodyVolume"
14099: volume11 = BodyVolume(doc)
14100: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14101: array306 = TypedArray("Profile", New Object() {profile3})
14102: model = doc.Models.AddFiniteExtrudedProtrusion(1, array306, PlaneSide(plane1, 2, 2), 0.01)
14103: stepName = "helpers.CheckFeature"
14104: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14105: stepName = "model.ExtrudedProtrusions.Item"
14106: feature12 = model.ExtrudedProtrusions.Item(1)
14107: stepName = "helpers.BasePlane"
14108: plane13 = BasePlane(doc, "YZ")
14109: stepName = "doc.RefPlanes.AddParallelByDistance"
14110: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
14111: stepName = "helpers.BasePlane"
14112: plane15 = BasePlane(doc, "XY")
14113: stepName = "doc.ProfileSets.Add"
14114: ps16 = doc.ProfileSets.Add()
14115: stepName = "ps16.Profiles.Add"
14116: profile17 = ps16.Profiles.Add(plane15)
14117: stepName = "profile17.Lines2d.AddBy2Points"
14118: line18 = profile17.Lines2d.AddBy2Points(Coordinate(profile17, 0.03, -0.01, 0.0, 0), Coordinate(profile17, 0.03, -0.01, 0.0, 1), Coordinate(profile17, 0.03, 0.07, 0.0, 0), Coordinate(profile17, 0.03, 0.07, 0.0, 1))
14119: stepName = "profile17.Dimensions.Constraint"
14120: profile17.Dimensions.Constraint = False
14121: stepName = "profile17.Dimensions.AddLength"
14122: dimension19 = profile17.Dimensions.AddLength(line18)
14123: stepName = "profile17.Relations2d.AddFix"
14124: profile17.Relations2d.AddFix(line18)
14125: stepName = "profile17.End"
14126: validation20 = profile17.[End](12)
14127: If CInt(validation20) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation20))
14128: stepName = "profile17.Visible"
14129: profile17.Visible = False
14130: stepName = "helpers.SurfaceBody"
14131: surface21 = SurfaceBody(doc, profile17, PlaneSide(plane15, 2, 3), 0.03)
14132: stepName = "helpers.SplitBody"
14133: SplitBody(doc, model, surface21)
            Case "F01a"
14135: stepName = "helpers.BasePlane"
14136: plane1 = BasePlane(doc, "XY")
14137: stepName = "doc.ProfileSets.Add"
14138: ps2 = doc.ProfileSets.Add()
14139: stepName = "ps2.Profiles.Add"
14140: profile3 = ps2.Profiles.Add(plane1)
14141: stepName = "profile3.Lines2d.AddBy2Points"
14142: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14143: stepName = "profile3.Lines2d.AddBy2Points"
14144: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14145: stepName = "profile3.Lines2d.AddBy2Points"
14146: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14147: stepName = "profile3.Lines2d.AddBy2Points"
14148: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14149: stepName = "profile3.Relations2d.AddKeypoint"
14150: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14151: stepName = "profile3.Relations2d.AddKeypoint"
14152: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14153: stepName = "profile3.Relations2d.AddKeypoint"
14154: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14155: stepName = "profile3.Relations2d.AddKeypoint"
14156: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14157: stepName = "profile3.Relations2d.AddFix"
14158: profile3.Relations2d.AddFix(line4)
14159: stepName = "profile3.Relations2d.AddFix"
14160: profile3.Relations2d.AddFix(line6)
14161: stepName = "profile3.Dimensions.Constraint"
14162: profile3.Dimensions.Constraint = False
14163: stepName = "profile3.Dimensions.AddLength"
14164: dimension8 = profile3.Dimensions.AddLength(line4)
14165: stepName = "profile3.Dimensions.AddLength"
14166: dimension9 = profile3.Dimensions.AddLength(line5)
14167: stepName = "profile3.End"
14168: validation10 = profile3.[End](12)
14169: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14170: stepName = "profile3.Visible"
14171: profile3.Visible = False
14172: stepName = "helpers.BodyVolume"
14173: volume11 = BodyVolume(doc)
14174: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14175: array307 = TypedArray("Profile", New Object() {profile3})
14176: model = doc.Models.AddFiniteExtrudedProtrusion(1, array307, PlaneSide(plane1, 2, 2), 0.01)
14177: stepName = "helpers.CheckFeature"
14178: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14179: stepName = "model.ExtrudedProtrusions.Item"
14180: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F01b"
14182: stepName = "helpers.BasePlane"
14183: plane1 = BasePlane(doc, "XY")
14184: stepName = "doc.ProfileSets.Add"
14185: ps2 = doc.ProfileSets.Add()
14186: stepName = "ps2.Profiles.Add"
14187: profile3 = ps2.Profiles.Add(plane1)
14188: stepName = "profile3.Lines2d.AddBy2Points"
14189: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14190: stepName = "profile3.Lines2d.AddBy2Points"
14191: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14192: stepName = "profile3.Lines2d.AddBy2Points"
14193: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14194: stepName = "profile3.Lines2d.AddBy2Points"
14195: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14196: stepName = "profile3.Relations2d.AddKeypoint"
14197: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14198: stepName = "profile3.Relations2d.AddKeypoint"
14199: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14200: stepName = "profile3.Relations2d.AddKeypoint"
14201: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14202: stepName = "profile3.Relations2d.AddKeypoint"
14203: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14204: stepName = "profile3.Relations2d.AddFix"
14205: profile3.Relations2d.AddFix(line4)
14206: stepName = "profile3.Relations2d.AddFix"
14207: profile3.Relations2d.AddFix(line6)
14208: stepName = "profile3.Dimensions.Constraint"
14209: profile3.Dimensions.Constraint = False
14210: stepName = "profile3.Dimensions.AddLength"
14211: dimension8 = profile3.Dimensions.AddLength(line4)
14212: stepName = "profile3.Dimensions.AddLength"
14213: dimension9 = profile3.Dimensions.AddLength(line5)
14214: stepName = "profile3.End"
14215: validation10 = profile3.[End](12)
14216: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14217: stepName = "profile3.Visible"
14218: profile3.Visible = False
14219: stepName = "helpers.BodyVolume"
14220: volume11 = BodyVolume(doc)
14221: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14222: array308 = TypedArray("Profile", New Object() {profile3})
14223: model = doc.Models.AddFiniteExtrudedProtrusion(1, array308, PlaneSide(plane1, 2, 2), 0.012)
14224: stepName = "helpers.CheckFeature"
14225: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14226: stepName = "model.ExtrudedProtrusions.Item"
14227: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F04a"
14229: stepName = "helpers.BasePlane"
14230: plane1 = BasePlane(doc, "XY")
14231: stepName = "doc.ProfileSets.Add"
14232: ps2 = doc.ProfileSets.Add()
14233: stepName = "ps2.Profiles.Add"
14234: profile3 = ps2.Profiles.Add(plane1)
14235: stepName = "profile3.Lines2d.AddBy2Points"
14236: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14237: stepName = "profile3.Lines2d.AddBy2Points"
14238: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14239: stepName = "profile3.Lines2d.AddBy2Points"
14240: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14241: stepName = "profile3.Lines2d.AddBy2Points"
14242: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14243: stepName = "profile3.Relations2d.AddKeypoint"
14244: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14245: stepName = "profile3.Relations2d.AddKeypoint"
14246: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14247: stepName = "profile3.Relations2d.AddKeypoint"
14248: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14249: stepName = "profile3.Relations2d.AddKeypoint"
14250: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14251: stepName = "profile3.Relations2d.AddFix"
14252: profile3.Relations2d.AddFix(line4)
14253: stepName = "profile3.Relations2d.AddFix"
14254: profile3.Relations2d.AddFix(line6)
14255: stepName = "profile3.Dimensions.Constraint"
14256: profile3.Dimensions.Constraint = False
14257: stepName = "profile3.Dimensions.AddLength"
14258: dimension8 = profile3.Dimensions.AddLength(line4)
14259: stepName = "profile3.Dimensions.AddLength"
14260: dimension9 = profile3.Dimensions.AddLength(line5)
14261: stepName = "profile3.End"
14262: validation10 = profile3.[End](12)
14263: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14264: stepName = "profile3.Visible"
14265: profile3.Visible = False
14266: stepName = "helpers.BodyVolume"
14267: volume11 = BodyVolume(doc)
14268: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14269: array309 = TypedArray("Profile", New Object() {profile3})
14270: model = doc.Models.AddFiniteExtrudedProtrusion(1, array309, PlaneSide(plane1, 2, 2), 0.01)
14271: stepName = "helpers.CheckFeature"
14272: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14273: stepName = "model.ExtrudedProtrusions.Item"
14274: feature12 = model.ExtrudedProtrusions.Item(1)
14275: stepName = "helpers.FaceAt"
14276: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14277: stepName = "doc.RefPlanes.AddParallelByDistance"
14278: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14279: stepName = "doc.ProfileSets.Add"
14280: ps15 = doc.ProfileSets.Add()
14281: stepName = "ps15.Profiles.Add"
14282: profile16 = ps15.Profiles.Add(plane14)
14283: stepName = "profile16.Holes2d.Add"
14284: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
14285: stepName = "profile16.End"
14286: validation18 = profile16.[End](1)
14287: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
14288: stepName = "profile16.Visible"
14289: profile16.Visible = False
14290: stepName = "doc.HoleDataCollection.Add"
14291: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
14292: stepName = "helpers.BodyVolume"
14293: volume21 = BodyVolume(doc)
14294: stepName = "model.Holes.AddThroughAll"
14295: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
14296: stepName = "helpers.CheckFeature"
14297: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "F04b"
14299: stepName = "helpers.BasePlane"
14300: plane1 = BasePlane(doc, "XY")
14301: stepName = "doc.ProfileSets.Add"
14302: ps2 = doc.ProfileSets.Add()
14303: stepName = "ps2.Profiles.Add"
14304: profile3 = ps2.Profiles.Add(plane1)
14305: stepName = "profile3.Lines2d.AddBy2Points"
14306: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14307: stepName = "profile3.Lines2d.AddBy2Points"
14308: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14309: stepName = "profile3.Lines2d.AddBy2Points"
14310: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14311: stepName = "profile3.Lines2d.AddBy2Points"
14312: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14313: stepName = "profile3.Relations2d.AddKeypoint"
14314: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14315: stepName = "profile3.Relations2d.AddKeypoint"
14316: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14317: stepName = "profile3.Relations2d.AddKeypoint"
14318: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14319: stepName = "profile3.Relations2d.AddKeypoint"
14320: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14321: stepName = "profile3.Relations2d.AddFix"
14322: profile3.Relations2d.AddFix(line4)
14323: stepName = "profile3.Relations2d.AddFix"
14324: profile3.Relations2d.AddFix(line6)
14325: stepName = "profile3.Dimensions.Constraint"
14326: profile3.Dimensions.Constraint = False
14327: stepName = "profile3.Dimensions.AddLength"
14328: dimension8 = profile3.Dimensions.AddLength(line4)
14329: stepName = "profile3.Dimensions.AddLength"
14330: dimension9 = profile3.Dimensions.AddLength(line5)
14331: stepName = "profile3.End"
14332: validation10 = profile3.[End](12)
14333: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14334: stepName = "profile3.Visible"
14335: profile3.Visible = False
14336: stepName = "helpers.BodyVolume"
14337: volume11 = BodyVolume(doc)
14338: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14339: array310 = TypedArray("Profile", New Object() {profile3})
14340: model = doc.Models.AddFiniteExtrudedProtrusion(1, array310, PlaneSide(plane1, 2, 2), 0.01)
14341: stepName = "helpers.CheckFeature"
14342: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14343: stepName = "model.ExtrudedProtrusions.Item"
14344: feature12 = model.ExtrudedProtrusions.Item(1)
14345: stepName = "helpers.FaceAt"
14346: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14347: stepName = "doc.RefPlanes.AddParallelByDistance"
14348: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14349: stepName = "doc.ProfileSets.Add"
14350: ps15 = doc.ProfileSets.Add()
14351: stepName = "ps15.Profiles.Add"
14352: profile16 = ps15.Profiles.Add(plane14)
14353: stepName = "profile16.Holes2d.Add"
14354: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
14355: stepName = "profile16.End"
14356: validation18 = profile16.[End](1)
14357: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
14358: stepName = "profile16.Visible"
14359: profile16.Visible = False
14360: stepName = "doc.HoleDataCollection.Add"
14361: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igCounterboreHole"), 0.005, 0.009, 0.003, 0.0, 0.0, 0)
14362: stepName = "helpers.BodyVolume"
14363: volume21 = BodyVolume(doc)
14364: stepName = "model.Holes.AddThroughAll"
14365: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
14366: stepName = "helpers.CheckFeature"
14367: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "F04c"
14369: stepName = "helpers.BasePlane"
14370: plane1 = BasePlane(doc, "XY")
14371: stepName = "doc.ProfileSets.Add"
14372: ps2 = doc.ProfileSets.Add()
14373: stepName = "ps2.Profiles.Add"
14374: profile3 = ps2.Profiles.Add(plane1)
14375: stepName = "profile3.Lines2d.AddBy2Points"
14376: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14377: stepName = "profile3.Lines2d.AddBy2Points"
14378: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14379: stepName = "profile3.Lines2d.AddBy2Points"
14380: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14381: stepName = "profile3.Lines2d.AddBy2Points"
14382: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14383: stepName = "profile3.Relations2d.AddKeypoint"
14384: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14385: stepName = "profile3.Relations2d.AddKeypoint"
14386: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14387: stepName = "profile3.Relations2d.AddKeypoint"
14388: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14389: stepName = "profile3.Relations2d.AddKeypoint"
14390: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14391: stepName = "profile3.Relations2d.AddFix"
14392: profile3.Relations2d.AddFix(line4)
14393: stepName = "profile3.Relations2d.AddFix"
14394: profile3.Relations2d.AddFix(line6)
14395: stepName = "profile3.Dimensions.Constraint"
14396: profile3.Dimensions.Constraint = False
14397: stepName = "profile3.Dimensions.AddLength"
14398: dimension8 = profile3.Dimensions.AddLength(line4)
14399: stepName = "profile3.Dimensions.AddLength"
14400: dimension9 = profile3.Dimensions.AddLength(line5)
14401: stepName = "profile3.End"
14402: validation10 = profile3.[End](12)
14403: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14404: stepName = "profile3.Visible"
14405: profile3.Visible = False
14406: stepName = "helpers.BodyVolume"
14407: volume11 = BodyVolume(doc)
14408: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14409: array311 = TypedArray("Profile", New Object() {profile3})
14410: model = doc.Models.AddFiniteExtrudedProtrusion(1, array311, PlaneSide(plane1, 2, 2), 0.01)
14411: stepName = "helpers.CheckFeature"
14412: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14413: stepName = "model.ExtrudedProtrusions.Item"
14414: feature12 = model.ExtrudedProtrusions.Item(1)
14415: stepName = "helpers.FaceAt"
14416: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14417: stepName = "doc.RefPlanes.AddParallelByDistance"
14418: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14419: stepName = "doc.ProfileSets.Add"
14420: ps15 = doc.ProfileSets.Add()
14421: stepName = "ps15.Profiles.Add"
14422: profile16 = ps15.Profiles.Add(plane14)
14423: stepName = "profile16.Holes2d.Add"
14424: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
14425: stepName = "profile16.End"
14426: validation18 = profile16.[End](1)
14427: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
14428: stepName = "profile16.Visible"
14429: profile16.Visible = False
14430: stepName = "doc.HoleDataCollection.Add"
14431: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
14432: stepName = "helpers.BodyVolume"
14433: volume21 = BodyVolume(doc)
14434: stepName = "model.Holes.AddFinite"
14435: hole20 = model.Holes.AddFinite(profile16, 1, 0.006, holedata19)
14436: stepName = "helpers.CheckFeature"
14437: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddFinite", False)
            Case "F04d"
14439: stepName = "helpers.BasePlane"
14440: plane1 = BasePlane(doc, "XY")
14441: stepName = "doc.ProfileSets.Add"
14442: ps2 = doc.ProfileSets.Add()
14443: stepName = "ps2.Profiles.Add"
14444: profile3 = ps2.Profiles.Add(plane1)
14445: stepName = "profile3.Lines2d.AddBy2Points"
14446: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14447: stepName = "profile3.Lines2d.AddBy2Points"
14448: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14449: stepName = "profile3.Lines2d.AddBy2Points"
14450: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14451: stepName = "profile3.Lines2d.AddBy2Points"
14452: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14453: stepName = "profile3.Relations2d.AddKeypoint"
14454: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14455: stepName = "profile3.Relations2d.AddKeypoint"
14456: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14457: stepName = "profile3.Relations2d.AddKeypoint"
14458: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14459: stepName = "profile3.Relations2d.AddKeypoint"
14460: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14461: stepName = "profile3.Relations2d.AddFix"
14462: profile3.Relations2d.AddFix(line4)
14463: stepName = "profile3.Relations2d.AddFix"
14464: profile3.Relations2d.AddFix(line6)
14465: stepName = "profile3.Dimensions.Constraint"
14466: profile3.Dimensions.Constraint = False
14467: stepName = "profile3.Dimensions.AddLength"
14468: dimension8 = profile3.Dimensions.AddLength(line4)
14469: stepName = "profile3.Dimensions.AddLength"
14470: dimension9 = profile3.Dimensions.AddLength(line5)
14471: stepName = "profile3.End"
14472: validation10 = profile3.[End](12)
14473: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14474: stepName = "profile3.Visible"
14475: profile3.Visible = False
14476: stepName = "helpers.BodyVolume"
14477: volume11 = BodyVolume(doc)
14478: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14479: array312 = TypedArray("Profile", New Object() {profile3})
14480: model = doc.Models.AddFiniteExtrudedProtrusion(1, array312, PlaneSide(plane1, 2, 2), 0.01)
14481: stepName = "helpers.CheckFeature"
14482: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14483: stepName = "model.ExtrudedProtrusions.Item"
14484: feature12 = model.ExtrudedProtrusions.Item(1)
14485: stepName = "helpers.FaceAt"
14486: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14487: stepName = "doc.RefPlanes.AddParallelByDistance"
14488: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14489: stepName = "doc.ProfileSets.Add"
14490: ps15 = doc.ProfileSets.Add()
14491: stepName = "ps15.Profiles.Add"
14492: profile16 = ps15.Profiles.Add(plane14)
14493: stepName = "profile16.Holes2d.Add"
14494: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
14495: stepName = "profile16.End"
14496: validation18 = profile16.[End](1)
14497: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
14498: stepName = "profile16.Visible"
14499: profile16.Visible = False
14500: stepName = "doc.HoleDataCollection.Add"
14501: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
14502: stepName = "helpers.FaceAt"
14503: face21 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14504: stepName = "helpers.FaceAt"
14505: face22 = FaceAt(model, 0.0, 0.0, 0.0, 0, 0, -1)
14506: stepName = "helpers.BodyVolume"
14507: volume23 = BodyVolume(doc)
14508: stepName = "model.Holes.AddFromTo"
14509: hole20 = model.Holes.AddFromTo(profile16, face21, face22, holedata19)
14510: stepName = "helpers.CheckFeature"
14511: CheckFeature(doc, hole20, volume23, "change", "model.Holes.AddFromTo", False)
            Case "F04e"
14513: stepName = "helpers.BasePlane"
14514: plane1 = BasePlane(doc, "XY")
14515: stepName = "doc.ProfileSets.Add"
14516: ps2 = doc.ProfileSets.Add()
14517: stepName = "ps2.Profiles.Add"
14518: profile3 = ps2.Profiles.Add(plane1)
14519: stepName = "profile3.Lines2d.AddBy2Points"
14520: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
14521: stepName = "profile3.Lines2d.AddBy2Points"
14522: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
14523: stepName = "profile3.Lines2d.AddBy2Points"
14524: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
14525: stepName = "profile3.Lines2d.AddBy2Points"
14526: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
14527: stepName = "profile3.Relations2d.AddKeypoint"
14528: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
14529: stepName = "profile3.Relations2d.AddKeypoint"
14530: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
14531: stepName = "profile3.Relations2d.AddKeypoint"
14532: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
14533: stepName = "profile3.Relations2d.AddKeypoint"
14534: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
14535: stepName = "profile3.Relations2d.AddFix"
14536: profile3.Relations2d.AddFix(line4)
14537: stepName = "profile3.Relations2d.AddFix"
14538: profile3.Relations2d.AddFix(line6)
14539: stepName = "profile3.Dimensions.Constraint"
14540: profile3.Dimensions.Constraint = False
14541: stepName = "profile3.Dimensions.AddLength"
14542: dimension8 = profile3.Dimensions.AddLength(line4)
14543: stepName = "profile3.Dimensions.AddLength"
14544: dimension9 = profile3.Dimensions.AddLength(line5)
14545: stepName = "profile3.End"
14546: validation10 = profile3.[End](12)
14547: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
14548: stepName = "profile3.Visible"
14549: profile3.Visible = False
14550: stepName = "helpers.BodyVolume"
14551: volume11 = BodyVolume(doc)
14552: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14553: array313 = TypedArray("Profile", New Object() {profile3})
14554: model = doc.Models.AddFiniteExtrudedProtrusion(1, array313, PlaneSide(plane1, 2, 2), 0.01)
14555: stepName = "helpers.CheckFeature"
14556: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14557: stepName = "model.ExtrudedProtrusions.Item"
14558: feature12 = model.ExtrudedProtrusions.Item(1)
14559: stepName = "helpers.FaceAt"
14560: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
14561: stepName = "doc.RefPlanes.AddParallelByDistance"
14562: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14563: stepName = "doc.ProfileSets.Add"
14564: ps15 = doc.ProfileSets.Add()
14565: stepName = "ps15.Profiles.Add"
14566: profile16 = ps15.Profiles.Add(plane14)
14567: stepName = "profile16.Holes2d.Add"
14568: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
14569: stepName = "profile16.End"
14570: validation18 = profile16.[End](1)
14571: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
14572: stepName = "profile16.Visible"
14573: profile16.Visible = False
14574: stepName = "doc.HoleDataCollection.Add"
14575: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 118)
14576: stepName = "helpers.BodyVolume"
14577: volume21 = BodyVolume(doc)
14578: stepName = "model.Holes.AddFinite"
14579: hole20 = model.Holes.AddFinite(profile16, 1, 0.006, holedata19)
14580: stepName = "helpers.CheckFeature"
14581: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddFinite", False)
            Case "F10a"
14583: stepName = "helpers.ComponentFile"
14584: filename1 = ComponentFile(doc, "F10a-block")
14585: stepName = "doc.Occurrences.AddByFilename"
14586: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14587: stepName = "helpers.ClearInitialRelations"
14588: ClearInitialRelations(occurrence2)
14589: stepName = "occurrence2.PutTransform"
14590: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14591: stepName = "doc.Relations3d.AddGround"
14592: ground3 = doc.Relations3d.AddGround(occurrence2)
14593: stepName = "helpers.ComponentFile"
14594: filename4 = ComponentFile(doc, "F10a-pin")
14595: stepName = "doc.Occurrences.AddByFilename"
14596: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14597: stepName = "helpers.ClearInitialRelations"
14598: ClearInitialRelations(occurrence5)
14599: stepName = "occurrence5.PutTransform"
14600: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14601: stepName = "helpers.FusionJoint"
14602: FusionJoint(doc, occurrence2, occurrence5, "rigid", 0.0)
14603: stepName = "helpers.CheckAssembly"
14604: CheckAssembly(doc, 2, 4, 3)
            Case "F10b"
14606: stepName = "helpers.ComponentFile"
14607: filename1 = ComponentFile(doc, "F10b-block")
14608: stepName = "doc.Occurrences.AddByFilename"
14609: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14610: stepName = "helpers.ClearInitialRelations"
14611: ClearInitialRelations(occurrence2)
14612: stepName = "occurrence2.PutTransform"
14613: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14614: stepName = "doc.Relations3d.AddGround"
14615: ground3 = doc.Relations3d.AddGround(occurrence2)
14616: stepName = "helpers.ComponentFile"
14617: filename4 = ComponentFile(doc, "F10b-pin")
14618: stepName = "doc.Occurrences.AddByFilename"
14619: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14620: stepName = "helpers.ClearInitialRelations"
14621: ClearInitialRelations(occurrence5)
14622: stepName = "occurrence5.PutTransform"
14623: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14624: stepName = "helpers.FusionJoint"
14625: FusionJoint(doc, occurrence2, occurrence5, "revolute", 0.0)
14626: stepName = "helpers.CheckAssembly"
14627: CheckAssembly(doc, 2, 3, 2)
            Case "F10c"
14629: stepName = "helpers.ComponentFile"
14630: filename1 = ComponentFile(doc, "F10c-block")
14631: stepName = "doc.Occurrences.AddByFilename"
14632: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14633: stepName = "helpers.ClearInitialRelations"
14634: ClearInitialRelations(occurrence2)
14635: stepName = "occurrence2.PutTransform"
14636: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14637: stepName = "doc.Relations3d.AddGround"
14638: ground3 = doc.Relations3d.AddGround(occurrence2)
14639: stepName = "helpers.ComponentFile"
14640: filename4 = ComponentFile(doc, "F10c-pin")
14641: stepName = "doc.Occurrences.AddByFilename"
14642: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14643: stepName = "helpers.ClearInitialRelations"
14644: ClearInitialRelations(occurrence5)
14645: stepName = "occurrence5.PutTransform"
14646: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14647: stepName = "helpers.FusionJoint"
14648: FusionJoint(doc, occurrence2, occurrence5, "slider", 0.0)
14649: stepName = "helpers.CheckAssembly"
14650: CheckAssembly(doc, 2, 3, 2)
            Case "F10d"
14652: stepName = "helpers.ComponentFile"
14653: filename1 = ComponentFile(doc, "F10d-block")
14654: stepName = "doc.Occurrences.AddByFilename"
14655: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14656: stepName = "helpers.ClearInitialRelations"
14657: ClearInitialRelations(occurrence2)
14658: stepName = "occurrence2.PutTransform"
14659: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14660: stepName = "doc.Relations3d.AddGround"
14661: ground3 = doc.Relations3d.AddGround(occurrence2)
14662: stepName = "helpers.ComponentFile"
14663: filename4 = ComponentFile(doc, "F10d-pin")
14664: stepName = "doc.Occurrences.AddByFilename"
14665: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14666: stepName = "helpers.ClearInitialRelations"
14667: ClearInitialRelations(occurrence5)
14668: stepName = "occurrence5.PutTransform"
14669: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14670: stepName = "helpers.FusionJoint"
14671: FusionJoint(doc, occurrence2, occurrence5, "rigid", 0.0)
14672: stepName = "ground3.Delete"
14673: ground3.Delete()
14674: stepName = "helpers.CheckAssembly"
14675: CheckAssembly(doc, 2, 3, 3)
            Case "F10e"
14677: stepName = "helpers.ComponentFile"
14678: filename1 = ComponentFile(doc, "F10e-block")
14679: stepName = "doc.Occurrences.AddByFilename"
14680: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14681: stepName = "helpers.ClearInitialRelations"
14682: ClearInitialRelations(occurrence2)
14683: stepName = "occurrence2.PutTransform"
14684: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14685: stepName = "doc.Relations3d.AddGround"
14686: ground3 = doc.Relations3d.AddGround(occurrence2)
14687: stepName = "helpers.ComponentFile"
14688: filename4 = ComponentFile(doc, "F10e-pin")
14689: stepName = "doc.Occurrences.AddByFilename"
14690: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14691: stepName = "helpers.ClearInitialRelations"
14692: ClearInitialRelations(occurrence5)
14693: stepName = "occurrence5.PutTransform"
14694: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14695: stepName = "helpers.FusionJoint"
14696: FusionJoint(doc, occurrence2, occurrence5, "rigid", 0.0)
14697: stepName = "occurrence5.Visible"
14698: occurrence5.Visible = False
14699: stepName = "helpers.CheckAssembly"
14700: CheckAssembly(doc, 2, 4, 3)
            Case "F10f"
14702: stepName = "helpers.ComponentFile"
14703: filename1 = ComponentFile(doc, "F10f-block")
14704: stepName = "doc.Occurrences.AddByFilename"
14705: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14706: stepName = "helpers.ClearInitialRelations"
14707: ClearInitialRelations(occurrence2)
14708: stepName = "occurrence2.PutTransform"
14709: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14710: stepName = "doc.Relations3d.AddGround"
14711: ground3 = doc.Relations3d.AddGround(occurrence2)
14712: stepName = "helpers.ComponentFile"
14713: filename4 = ComponentFile(doc, "F10f-pin")
14714: stepName = "doc.Occurrences.AddByFilename"
14715: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14716: stepName = "helpers.ClearInitialRelations"
14717: ClearInitialRelations(occurrence5)
14718: stepName = "occurrence5.PutTransform"
14719: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14720: stepName = "helpers.FusionJoint"
14721: FusionJoint(doc, occurrence2, occurrence5, "slider", 0.0)
14722: stepName = "helpers.DriveJoint"
14723: DriveJoint(occurrence5, "slider", 0.005, 0)
14724: stepName = "helpers.CheckAssembly"
14725: CheckAssembly(doc, 2, 3, 2)
            Case "F10g"
14727: stepName = "helpers.ComponentFile"
14728: filename1 = ComponentFile(doc, "F10g-block")
14729: stepName = "doc.Occurrences.AddByFilename"
14730: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14731: stepName = "helpers.ClearInitialRelations"
14732: ClearInitialRelations(occurrence2)
14733: stepName = "occurrence2.PutTransform"
14734: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
14735: stepName = "doc.Relations3d.AddGround"
14736: ground3 = doc.Relations3d.AddGround(occurrence2)
14737: stepName = "helpers.ComponentFile"
14738: filename4 = ComponentFile(doc, "F10g-pin")
14739: stepName = "doc.Occurrences.AddByFilename"
14740: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14741: stepName = "helpers.ClearInitialRelations"
14742: ClearInitialRelations(occurrence5)
14743: stepName = "occurrence5.PutTransform"
14744: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
14745: stepName = "helpers.FusionJoint"
14746: FusionJoint(doc, occurrence2, occurrence5, "revolute", 0.0)
14747: stepName = "helpers.DriveJoint"
14748: DriveJoint(occurrence5, "revolute", 0.0, 90)
14749: stepName = "helpers.CheckAssembly"
14750: CheckAssembly(doc, 2, 3, 2)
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
14764: stepName = "helpers.BasePlane"
14765: plane1 = BasePlane(doc, "XZ")
14766: stepName = "doc.ProfileSets.Add"
14767: ps2 = doc.ProfileSets.Add()
14768: stepName = "ps2.Profiles.Add"
14769: profile3 = ps2.Profiles.Add(plane1)
14770: stepName = "profile3.Lines2d.AddBy2Points"
14771: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.0, 0.0, 0), Coordinate(profile3, 0.04, 0.0, 0.0, 1))
14772: stepName = "profile3.Dimensions.Constraint"
14773: profile3.Dimensions.Constraint = False
14774: stepName = "profile3.Dimensions.AddLength"
14775: dimension5 = profile3.Dimensions.AddLength(line4)
14776: stepName = "profile3.Lines2d.AddBy2Points"
14777: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.0, 0.0, 0), Coordinate(profile3, 0.04, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.0, 0.005, 0), Coordinate(profile3, 0.04, 0.0, 0.005, 1))
14778: stepName = "profile3.Dimensions.Constraint"
14779: profile3.Dimensions.Constraint = False
14780: stepName = "profile3.Dimensions.AddLength"
14781: dimension7 = profile3.Dimensions.AddLength(line6)
14782: stepName = "profile3.Lines2d.AddBy2Points"
14783: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.0, 0.005, 0), Coordinate(profile3, 0.04, 0.0, 0.005, 1), Coordinate(profile3, 0.005, 0.0, 0.005, 0), Coordinate(profile3, 0.005, 0.0, 0.005, 1))
14784: stepName = "profile3.Dimensions.Constraint"
14785: profile3.Dimensions.Constraint = False
14786: stepName = "profile3.Dimensions.AddLength"
14787: dimension9 = profile3.Dimensions.AddLength(line8)
14788: stepName = "profile3.Lines2d.AddBy2Points"
14789: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.0, 0.005, 0), Coordinate(profile3, 0.005, 0.0, 0.005, 1), Coordinate(profile3, 0.005, 0.0, 0.03, 0), Coordinate(profile3, 0.005, 0.0, 0.03, 1))
14790: stepName = "profile3.Dimensions.Constraint"
14791: profile3.Dimensions.Constraint = False
14792: stepName = "profile3.Dimensions.AddLength"
14793: dimension11 = profile3.Dimensions.AddLength(line10)
14794: stepName = "profile3.Lines2d.AddBy2Points"
14795: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.0, 0.03, 0), Coordinate(profile3, 0.005, 0.0, 0.03, 1), Coordinate(profile3, 0.0, 0.0, 0.03, 0), Coordinate(profile3, 0.0, 0.0, 0.03, 1))
14796: stepName = "profile3.Dimensions.Constraint"
14797: profile3.Dimensions.Constraint = False
14798: stepName = "profile3.Dimensions.AddLength"
14799: dimension13 = profile3.Dimensions.AddLength(line12)
14800: stepName = "profile3.Lines2d.AddBy2Points"
14801: line14 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.03, 0), Coordinate(profile3, 0.0, 0.0, 0.03, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
14802: stepName = "profile3.Dimensions.Constraint"
14803: profile3.Dimensions.Constraint = False
14804: stepName = "profile3.Dimensions.AddLength"
14805: dimension15 = profile3.Dimensions.AddLength(line14)
14806: stepName = "profile3.Relations2d.AddKeypoint"
14807: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
14808: stepName = "profile3.Relations2d.AddKeypoint"
14809: profile3.Relations2d.AddKeypoint(line6, 1, line8, 0)
14810: stepName = "profile3.Relations2d.AddKeypoint"
14811: profile3.Relations2d.AddKeypoint(line8, 1, line10, 0)
14812: stepName = "profile3.Relations2d.AddKeypoint"
14813: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
14814: stepName = "profile3.Relations2d.AddKeypoint"
14815: profile3.Relations2d.AddKeypoint(line12, 1, line14, 0)
14816: stepName = "profile3.Relations2d.AddFix"
14817: profile3.Relations2d.AddFix(line4)
14818: stepName = "profile3.End"
14819: validation16 = profile3.[End](12)
14820: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
14821: stepName = "profile3.Visible"
14822: profile3.Visible = False
14823: stepName = "helpers.BodyVolume"
14824: volume17 = BodyVolume(doc)
14825: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14826: array314 = TypedArray("Profile", New Object() {profile3})
14827: model = doc.Models.AddFiniteExtrudedProtrusion(1, array314, PlaneSide(plane1, 1, 2), 0.03)
14828: stepName = "helpers.CheckFeature"
14829: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14830: stepName = "model.ExtrudedProtrusions.Item"
14831: feature18 = model.ExtrudedProtrusions.Item(1)
14832: stepName = "helpers.FaceAt"
14833: face19 = FaceAt(model, 0.025, 0.015, 0.005, 0, 0, 1)
14834: stepName = "doc.RefPlanes.AddParallelByDistance"
14835: plane20 = doc.RefPlanes.AddParallelByDistance(face19, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14836: stepName = "doc.ProfileSets.Add"
14837: ps21 = doc.ProfileSets.Add()
14838: stepName = "ps21.Profiles.Add"
14839: profile22 = ps21.Profiles.Add(plane20)
14840: stepName = "profile22.Holes2d.Add"
14841: point23 = profile22.Holes2d.Add(Coordinate(profile22, 0.025, 0.015, 0.005, 0), Coordinate(profile22, 0.025, 0.015, 0.005, 1))
14842: stepName = "profile22.End"
14843: validation24 = profile22.[End](1)
14844: If CInt(validation24) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation24))
14845: stepName = "profile22.Visible"
14846: profile22.Visible = False
14847: stepName = "doc.HoleDataCollection.Add"
14848: holedata25 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
14849: stepName = "helpers.BodyVolume"
14850: volume27 = BodyVolume(doc)
14851: stepName = "model.Holes.AddThroughAll"
14852: hole26 = model.Holes.AddThroughAll(profile22, 1, holedata25)
14853: stepName = "helpers.CheckFeature"
14854: CheckFeature(doc, hole26, volume27, "change", "model.Holes.AddThroughAll", False)
            Case "D05a"
            Case "D06a"
14857: stepName = "helpers.BasePlane"
14858: plane1 = BasePlane(doc, "XY")
14859: stepName = "doc.ProfileSets.Add"
14860: ps2 = doc.ProfileSets.Add()
14861: stepName = "ps2.Profiles.Add"
14862: profile3 = ps2.Profiles.Add(plane1)
14863: stepName = "profile3.Lines2d.AddBy2Points"
14864: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
14865: stepName = "profile3.Dimensions.Constraint"
14866: profile3.Dimensions.Constraint = False
14867: stepName = "profile3.Dimensions.AddLength"
14868: dimension5 = profile3.Dimensions.AddLength(line4)
14869: stepName = "profile3.Lines2d.AddBy2Points"
14870: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.02, 0.0, 0), Coordinate(profile3, 0.06, 0.02, 0.0, 1))
14871: stepName = "profile3.Dimensions.Constraint"
14872: profile3.Dimensions.Constraint = False
14873: stepName = "profile3.Dimensions.AddLength"
14874: dimension7 = profile3.Dimensions.AddLength(line6)
14875: stepName = "profile3.Lines2d.AddBy2Points"
14876: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.02, 0.0, 0), Coordinate(profile3, 0.06, 0.02, 0.0, 1), Coordinate(profile3, 0.04, 0.04, 0.0, 0), Coordinate(profile3, 0.04, 0.04, 0.0, 1))
14877: stepName = "profile3.Dimensions.Constraint"
14878: profile3.Dimensions.Constraint = False
14879: stepName = "profile3.Dimensions.AddLength"
14880: dimension9 = profile3.Dimensions.AddLength(line8)
14881: stepName = "profile3.Lines2d.AddBy2Points"
14882: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.04, 0.0, 0), Coordinate(profile3, 0.04, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
14883: stepName = "profile3.Dimensions.Constraint"
14884: profile3.Dimensions.Constraint = False
14885: stepName = "profile3.Dimensions.AddLength"
14886: dimension11 = profile3.Dimensions.AddLength(line10)
14887: stepName = "profile3.Lines2d.AddBy2Points"
14888: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
14889: stepName = "profile3.Dimensions.Constraint"
14890: profile3.Dimensions.Constraint = False
14891: stepName = "profile3.Dimensions.AddLength"
14892: dimension13 = profile3.Dimensions.AddLength(line12)
14893: stepName = "profile3.Relations2d.AddKeypoint"
14894: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
14895: stepName = "profile3.Relations2d.AddKeypoint"
14896: profile3.Relations2d.AddKeypoint(line6, 1, line8, 0)
14897: stepName = "profile3.Relations2d.AddKeypoint"
14898: profile3.Relations2d.AddKeypoint(line8, 1, line10, 0)
14899: stepName = "profile3.Relations2d.AddKeypoint"
14900: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
14901: stepName = "profile3.Relations2d.AddFix"
14902: profile3.Relations2d.AddFix(line4)
14903: stepName = "profile3.End"
14904: validation14 = profile3.[End](12)
14905: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
14906: stepName = "profile3.Visible"
14907: profile3.Visible = False
14908: stepName = "helpers.BodyVolume"
14909: volume15 = BodyVolume(doc)
14910: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
14911: array315 = TypedArray("Profile", New Object() {profile3})
14912: model = doc.Models.AddFiniteExtrudedProtrusion(1, array315, PlaneSide(plane1, 2, 2), 0.01)
14913: stepName = "helpers.CheckFeature"
14914: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
14915: stepName = "model.ExtrudedProtrusions.Item"
14916: feature16 = model.ExtrudedProtrusions.Item(1)
14917: stepName = "helpers.FaceAt"
14918: face17 = FaceAt(model, 0.02, 0.02, 0.01, 0, 0, 1)
14919: stepName = "doc.RefPlanes.AddParallelByDistance"
14920: plane18 = doc.RefPlanes.AddParallelByDistance(face17, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
14921: stepName = "doc.ProfileSets.Add"
14922: ps19 = doc.ProfileSets.Add()
14923: stepName = "ps19.Profiles.Add"
14924: profile20 = ps19.Profiles.Add(plane18)
14925: stepName = "profile20.Holes2d.Add"
14926: point21 = profile20.Holes2d.Add(Coordinate(profile20, 0.02, 0.02, 0.01, 0), Coordinate(profile20, 0.02, 0.02, 0.01, 1))
14927: stepName = "profile20.End"
14928: validation22 = profile20.[End](1)
14929: If CInt(validation22) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation22))
14930: stepName = "profile20.Visible"
14931: profile20.Visible = False
14932: stepName = "doc.HoleDataCollection.Add"
14933: holedata23 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.01, 0.0, 0.0, 0.0, 0.0, 0)
14934: stepName = "helpers.BodyVolume"
14935: volume25 = BodyVolume(doc)
14936: stepName = "model.Holes.AddThroughAll"
14937: hole24 = model.Holes.AddThroughAll(profile20, 1, holedata23)
14938: stepName = "helpers.CheckFeature"
14939: CheckFeature(doc, hole24, volume25, "change", "model.Holes.AddThroughAll", False)
            Case "D08a"
            Case "D08b"
            Case "D09a"
            Case "D09b"
            Case "A12a/A12-sub"
14945: stepName = "helpers.Dependency"
14946: filename1 = Dependency("P01a")
14947: stepName = "doc.Occurrences.AddByFilename"
14948: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14949: stepName = "helpers.ClearInitialRelations"
14950: ClearInitialRelations(occurrence2)
14951: stepName = "occurrence2.PutTransform"
14952: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
14953: stepName = "doc.Relations3d.AddGround"
14954: ground3 = doc.Relations3d.AddGround(occurrence2)
14955: stepName = "helpers.Dependency"
14956: filename4 = Dependency("P16a")
14957: stepName = "doc.Occurrences.AddByFilename"
14958: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14959: stepName = "helpers.ClearInitialRelations"
14960: ClearInitialRelations(occurrence5)
14961: stepName = "occurrence5.PutTransform"
14962: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
14963: stepName = "doc.Relations3d.AddGround"
14964: ground6 = doc.Relations3d.AddGround(occurrence5)
14965: stepName = "helpers.CheckAssembly"
14966: CheckAssembly(doc, 2, 2, 0)
            Case "A12b/A12-sub"
14968: stepName = "helpers.Dependency"
14969: filename1 = Dependency("P01a")
14970: stepName = "doc.Occurrences.AddByFilename"
14971: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14972: stepName = "helpers.ClearInitialRelations"
14973: ClearInitialRelations(occurrence2)
14974: stepName = "occurrence2.PutTransform"
14975: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
14976: stepName = "doc.Relations3d.AddGround"
14977: ground3 = doc.Relations3d.AddGround(occurrence2)
14978: stepName = "helpers.Dependency"
14979: filename4 = Dependency("P16a")
14980: stepName = "doc.Occurrences.AddByFilename"
14981: occurrence5 = doc.Occurrences.AddByFilename(filename4)
14982: stepName = "helpers.ClearInitialRelations"
14983: ClearInitialRelations(occurrence5)
14984: stepName = "occurrence5.PutTransform"
14985: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
14986: stepName = "doc.Relations3d.AddGround"
14987: ground6 = doc.Relations3d.AddGround(occurrence5)
14988: stepName = "helpers.CheckAssembly"
14989: CheckAssembly(doc, 2, 2, 0)
            Case "A12c/A12-sub"
14991: stepName = "helpers.Dependency"
14992: filename1 = Dependency("P01a")
14993: stepName = "doc.Occurrences.AddByFilename"
14994: occurrence2 = doc.Occurrences.AddByFilename(filename1)
14995: stepName = "helpers.ClearInitialRelations"
14996: ClearInitialRelations(occurrence2)
14997: stepName = "occurrence2.PutTransform"
14998: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
14999: stepName = "doc.Relations3d.AddGround"
15000: ground3 = doc.Relations3d.AddGround(occurrence2)
15001: stepName = "helpers.Dependency"
15002: filename4 = Dependency("P16a")
15003: stepName = "doc.Occurrences.AddByFilename"
15004: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15005: stepName = "helpers.ClearInitialRelations"
15006: ClearInitialRelations(occurrence5)
15007: stepName = "occurrence5.PutTransform"
15008: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15009: stepName = "doc.Relations3d.AddGround"
15010: ground6 = doc.Relations3d.AddGround(occurrence5)
15011: stepName = "helpers.CheckAssembly"
15012: CheckAssembly(doc, 2, 2, 0)
            Case "A13a/A13-pair"
15014: stepName = "helpers.Dependency"
15015: filename1 = Dependency("P01a")
15016: stepName = "doc.Occurrences.AddByFilename"
15017: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15018: stepName = "helpers.ClearInitialRelations"
15019: ClearInitialRelations(occurrence2)
15020: stepName = "occurrence2.PutTransform"
15021: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15022: stepName = "doc.Relations3d.AddGround"
15023: ground3 = doc.Relations3d.AddGround(occurrence2)
15024: stepName = "helpers.Dependency"
15025: filename4 = Dependency("P16a")
15026: stepName = "doc.Occurrences.AddByFilename"
15027: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15028: stepName = "helpers.ClearInitialRelations"
15029: ClearInitialRelations(occurrence5)
15030: stepName = "occurrence5.PutTransform"
15031: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15032: stepName = "doc.Relations3d.AddGround"
15033: ground6 = doc.Relations3d.AddGround(occurrence5)
15034: stepName = "helpers.CheckAssembly"
15035: CheckAssembly(doc, 2, 2, 0)
            Case "A13a/A13-mid"
15037: stepName = "helpers.Dependency"
15038: filename1 = Dependency("P02a")
15039: stepName = "doc.Occurrences.AddByFilename"
15040: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15041: stepName = "helpers.ClearInitialRelations"
15042: ClearInitialRelations(occurrence2)
15043: stepName = "occurrence2.PutTransform"
15044: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15045: stepName = "doc.Relations3d.AddGround"
15046: ground3 = doc.Relations3d.AddGround(occurrence2)
15047: stepName = "helpers.SubAssemblyFile"
15048: filename4 = SubAssemblyFile(doc, "A13a/A13-pair", "A13-pair")
15049: stepName = "doc.Occurrences.AddByFilename"
15050: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15051: stepName = "helpers.ClearInitialRelations"
15052: ClearInitialRelations(occurrence5)
15053: stepName = "occurrence5.PutTransform"
15054: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15055: stepName = "doc.Relations3d.AddGround"
15056: ground6 = doc.Relations3d.AddGround(occurrence5)
15057: stepName = "helpers.CheckAssembly"
15058: CheckAssembly(doc, 2, 2, 0)
            Case "A13b/A13-pair"
15060: stepName = "helpers.Dependency"
15061: filename1 = Dependency("P01a")
15062: stepName = "doc.Occurrences.AddByFilename"
15063: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15064: stepName = "helpers.ClearInitialRelations"
15065: ClearInitialRelations(occurrence2)
15066: stepName = "occurrence2.PutTransform"
15067: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15068: stepName = "doc.Relations3d.AddGround"
15069: ground3 = doc.Relations3d.AddGround(occurrence2)
15070: stepName = "helpers.Dependency"
15071: filename4 = Dependency("P16a")
15072: stepName = "doc.Occurrences.AddByFilename"
15073: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15074: stepName = "helpers.ClearInitialRelations"
15075: ClearInitialRelations(occurrence5)
15076: stepName = "occurrence5.PutTransform"
15077: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15078: stepName = "doc.Relations3d.AddGround"
15079: ground6 = doc.Relations3d.AddGround(occurrence5)
15080: stepName = "helpers.CheckAssembly"
15081: CheckAssembly(doc, 2, 2, 0)
            Case "A13b/A13-mid"
15083: stepName = "helpers.Dependency"
15084: filename1 = Dependency("P02a")
15085: stepName = "doc.Occurrences.AddByFilename"
15086: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15087: stepName = "helpers.ClearInitialRelations"
15088: ClearInitialRelations(occurrence2)
15089: stepName = "occurrence2.PutTransform"
15090: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15091: stepName = "doc.Relations3d.AddGround"
15092: ground3 = doc.Relations3d.AddGround(occurrence2)
15093: stepName = "helpers.SubAssemblyFile"
15094: filename4 = SubAssemblyFile(doc, "A13b/A13-pair", "A13-pair")
15095: stepName = "doc.Occurrences.AddByFilename"
15096: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15097: stepName = "helpers.ClearInitialRelations"
15098: ClearInitialRelations(occurrence5)
15099: stepName = "occurrence5.PutTransform"
15100: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15101: stepName = "doc.Relations3d.AddGround"
15102: ground6 = doc.Relations3d.AddGround(occurrence5)
15103: stepName = "helpers.CheckAssembly"
15104: CheckAssembly(doc, 2, 2, 0)
            Case "A21a/A21-pair"
15106: stepName = "helpers.Dependency"
15107: filename1 = Dependency("P01a")
15108: stepName = "doc.Occurrences.AddByFilename"
15109: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15110: stepName = "helpers.ClearInitialRelations"
15111: ClearInitialRelations(occurrence2)
15112: stepName = "occurrence2.PutTransform"
15113: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15114: stepName = "doc.Relations3d.AddGround"
15115: ground3 = doc.Relations3d.AddGround(occurrence2)
15116: stepName = "helpers.Dependency"
15117: filename4 = Dependency("P16a")
15118: stepName = "doc.Occurrences.AddByFilename"
15119: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15120: stepName = "helpers.ClearInitialRelations"
15121: ClearInitialRelations(occurrence5)
15122: stepName = "occurrence5.PutTransform"
15123: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15124: stepName = "doc.Relations3d.AddGround"
15125: ground6 = doc.Relations3d.AddGround(occurrence5)
15126: stepName = "helpers.CheckAssembly"
15127: CheckAssembly(doc, 2, 2, 0)
            Case "A21b/A21-pair"
15129: stepName = "helpers.Dependency"
15130: filename1 = Dependency("P01a")
15131: stepName = "doc.Occurrences.AddByFilename"
15132: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15133: stepName = "helpers.ClearInitialRelations"
15134: ClearInitialRelations(occurrence2)
15135: stepName = "occurrence2.PutTransform"
15136: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15137: stepName = "doc.Relations3d.AddGround"
15138: ground3 = doc.Relations3d.AddGround(occurrence2)
15139: stepName = "helpers.Dependency"
15140: filename4 = Dependency("P16a")
15141: stepName = "doc.Occurrences.AddByFilename"
15142: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15143: stepName = "helpers.ClearInitialRelations"
15144: ClearInitialRelations(occurrence5)
15145: stepName = "occurrence5.PutTransform"
15146: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15147: stepName = "doc.Relations3d.AddGround"
15148: ground6 = doc.Relations3d.AddGround(occurrence5)
15149: stepName = "helpers.CheckAssembly"
15150: CheckAssembly(doc, 2, 2, 0)
            Case "A21c/A21-pair"
15152: stepName = "helpers.Dependency"
15153: filename1 = Dependency("P01a")
15154: stepName = "doc.Occurrences.AddByFilename"
15155: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15156: stepName = "helpers.ClearInitialRelations"
15157: ClearInitialRelations(occurrence2)
15158: stepName = "occurrence2.PutTransform"
15159: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15160: stepName = "doc.Relations3d.AddGround"
15161: ground3 = doc.Relations3d.AddGround(occurrence2)
15162: stepName = "helpers.Dependency"
15163: filename4 = Dependency("P16a")
15164: stepName = "doc.Occurrences.AddByFilename"
15165: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15166: stepName = "helpers.ClearInitialRelations"
15167: ClearInitialRelations(occurrence5)
15168: stepName = "occurrence5.PutTransform"
15169: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15170: stepName = "doc.Relations3d.AddGround"
15171: ground6 = doc.Relations3d.AddGround(occurrence5)
15172: stepName = "helpers.CheckAssembly"
15173: CheckAssembly(doc, 2, 2, 0)
            Case "A22a/A21-pair"
15175: stepName = "helpers.Dependency"
15176: filename1 = Dependency("P01a")
15177: stepName = "doc.Occurrences.AddByFilename"
15178: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15179: stepName = "helpers.ClearInitialRelations"
15180: ClearInitialRelations(occurrence2)
15181: stepName = "occurrence2.PutTransform"
15182: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15183: stepName = "doc.Relations3d.AddGround"
15184: ground3 = doc.Relations3d.AddGround(occurrence2)
15185: stepName = "helpers.Dependency"
15186: filename4 = Dependency("P16a")
15187: stepName = "doc.Occurrences.AddByFilename"
15188: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15189: stepName = "helpers.ClearInitialRelations"
15190: ClearInitialRelations(occurrence5)
15191: stepName = "occurrence5.PutTransform"
15192: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15193: stepName = "doc.Relations3d.AddGround"
15194: ground6 = doc.Relations3d.AddGround(occurrence5)
15195: stepName = "helpers.CheckAssembly"
15196: CheckAssembly(doc, 2, 2, 0)
            Case "A22b/A21-pair"
15198: stepName = "helpers.Dependency"
15199: filename1 = Dependency("P01a")
15200: stepName = "doc.Occurrences.AddByFilename"
15201: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15202: stepName = "helpers.ClearInitialRelations"
15203: ClearInitialRelations(occurrence2)
15204: stepName = "occurrence2.PutTransform"
15205: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15206: stepName = "doc.Relations3d.AddGround"
15207: ground3 = doc.Relations3d.AddGround(occurrence2)
15208: stepName = "helpers.Dependency"
15209: filename4 = Dependency("P16a")
15210: stepName = "doc.Occurrences.AddByFilename"
15211: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15212: stepName = "helpers.ClearInitialRelations"
15213: ClearInitialRelations(occurrence5)
15214: stepName = "occurrence5.PutTransform"
15215: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15216: stepName = "doc.Relations3d.AddGround"
15217: ground6 = doc.Relations3d.AddGround(occurrence5)
15218: stepName = "helpers.CheckAssembly"
15219: CheckAssembly(doc, 2, 2, 0)
            Case "A24a/A24-pair"
15221: stepName = "helpers.Dependency"
15222: filename1 = Dependency("P01a")
15223: stepName = "doc.Occurrences.AddByFilename"
15224: occurrence2 = doc.Occurrences.AddByFilename(filename1)
15225: stepName = "helpers.ClearInitialRelations"
15226: ClearInitialRelations(occurrence2)
15227: stepName = "occurrence2.PutTransform"
15228: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
15229: stepName = "doc.Relations3d.AddGround"
15230: ground3 = doc.Relations3d.AddGround(occurrence2)
15231: stepName = "helpers.Dependency"
15232: filename4 = Dependency("P16a")
15233: stepName = "doc.Occurrences.AddByFilename"
15234: occurrence5 = doc.Occurrences.AddByFilename(filename4)
15235: stepName = "helpers.ClearInitialRelations"
15236: ClearInitialRelations(occurrence5)
15237: stepName = "occurrence5.PutTransform"
15238: occurrence5.PutTransform(0.0, 0.0, 0.01, 0, 0, 0)
15239: stepName = "occurrence5.OccurrenceDocument.Models.Item"
15240: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
15241: stepName = "helpers.FaceAt"
15242: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
15243: stepName = "doc.CreateReference"
15244: reference8 = doc.CreateReference(occurrence5, face7)
15245: stepName = "occurrence2.OccurrenceDocument.Models.Item"
15246: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
15247: stepName = "helpers.FaceAt"
15248: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
15249: stepName = "doc.CreateReference"
15250: reference11 = doc.CreateReference(occurrence2, face10)
15251: stepName = "doc.Relations3d.AddPlanar"
15252: array316 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
15253: array317 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
15254: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array316, array317)
15255: stepName = "relation12.FixedOffset"
15256: relation12.FixedOffset = True
15257: stepName = "relation12.Offset"
15258: relation12.Offset = 0.0
15259: stepName = "relation12.NormalsAligned"
15260: relation12.NormalsAligned = False
15261: stepName = "helpers.CheckJoint"
15262: CheckJoint(relation12, "planar", 0.0, 0.0, False)
15263: stepName = "helpers.CheckAssembly"
15264: CheckAssembly(doc, 2, 2, 1)
            Case "A24b/A24-pair"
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
15284: stepName = "occurrence5.OccurrenceDocument.Models.Item"
15285: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
15286: stepName = "helpers.FaceAt"
15287: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.0, 0, 0, -1)
15288: stepName = "doc.CreateReference"
15289: reference8 = doc.CreateReference(occurrence5, face7)
15290: stepName = "occurrence2.OccurrenceDocument.Models.Item"
15291: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
15292: stepName = "helpers.FaceAt"
15293: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
15294: stepName = "doc.CreateReference"
15295: reference11 = doc.CreateReference(occurrence2, face10)
15296: stepName = "doc.Relations3d.AddPlanar"
15297: array318 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
15298: array319 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
15299: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array318, array319)
15300: stepName = "relation12.FixedOffset"
15301: relation12.FixedOffset = True
15302: stepName = "relation12.Offset"
15303: relation12.Offset = 0.0
15304: stepName = "relation12.NormalsAligned"
15305: relation12.NormalsAligned = False
15306: stepName = "helpers.CheckJoint"
15307: CheckJoint(relation12, "planar", 0.0, 0.0, False)
15308: stepName = "helpers.CheckAssembly"
15309: CheckAssembly(doc, 2, 2, 1)
            Case "F10a-block"
15311: stepName = "helpers.BasePlane"
15312: plane1 = BasePlane(doc, "XY")
15313: stepName = "doc.ProfileSets.Add"
15314: ps2 = doc.ProfileSets.Add()
15315: stepName = "ps2.Profiles.Add"
15316: profile3 = ps2.Profiles.Add(plane1)
15317: stepName = "profile3.Lines2d.AddBy2Points"
15318: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15319: stepName = "profile3.Lines2d.AddBy2Points"
15320: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15321: stepName = "profile3.Lines2d.AddBy2Points"
15322: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15323: stepName = "profile3.Lines2d.AddBy2Points"
15324: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15325: stepName = "profile3.Relations2d.AddKeypoint"
15326: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15327: stepName = "profile3.Relations2d.AddKeypoint"
15328: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15329: stepName = "profile3.Relations2d.AddKeypoint"
15330: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15331: stepName = "profile3.Relations2d.AddKeypoint"
15332: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15333: stepName = "profile3.Relations2d.AddFix"
15334: profile3.Relations2d.AddFix(line4)
15335: stepName = "profile3.Relations2d.AddFix"
15336: profile3.Relations2d.AddFix(line6)
15337: stepName = "profile3.Dimensions.Constraint"
15338: profile3.Dimensions.Constraint = False
15339: stepName = "profile3.Dimensions.AddLength"
15340: dimension8 = profile3.Dimensions.AddLength(line4)
15341: stepName = "profile3.Dimensions.AddLength"
15342: dimension9 = profile3.Dimensions.AddLength(line5)
15343: stepName = "profile3.End"
15344: validation10 = profile3.[End](12)
15345: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15346: stepName = "profile3.Visible"
15347: profile3.Visible = False
15348: stepName = "helpers.BodyVolume"
15349: volume11 = BodyVolume(doc)
15350: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15351: array320 = TypedArray("Profile", New Object() {profile3})
15352: model = doc.Models.AddFiniteExtrudedProtrusion(1, array320, PlaneSide(plane1, 2, 2), 0.01)
15353: stepName = "helpers.CheckFeature"
15354: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15355: stepName = "model.ExtrudedProtrusions.Item"
15356: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10a-pin"
15358: stepName = "helpers.BasePlane"
15359: plane1 = BasePlane(doc, "XY")
15360: stepName = "doc.ProfileSets.Add"
15361: ps2 = doc.ProfileSets.Add()
15362: stepName = "ps2.Profiles.Add"
15363: profile3 = ps2.Profiles.Add(plane1)
15364: stepName = "profile3.Circles2d.AddByCenterRadius"
15365: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15366: stepName = "profile3.Relations2d.AddFix"
15367: profile3.Relations2d.AddFix(circle4)
15368: stepName = "profile3.Dimensions.Constraint"
15369: profile3.Dimensions.Constraint = False
15370: stepName = "profile3.Dimensions.AddCircularDiameter"
15371: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15372: stepName = "profile3.End"
15373: validation6 = profile3.[End](12)
15374: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15375: stepName = "profile3.Visible"
15376: profile3.Visible = False
15377: stepName = "helpers.BodyVolume"
15378: volume7 = BodyVolume(doc)
15379: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15380: array321 = TypedArray("Profile", New Object() {profile3})
15381: model = doc.Models.AddFiniteExtrudedProtrusion(1, array321, PlaneSide(plane1, 2, 2), 0.02)
15382: stepName = "helpers.CheckFeature"
15383: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15384: stepName = "model.ExtrudedProtrusions.Item"
15385: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10b-block"
15387: stepName = "helpers.BasePlane"
15388: plane1 = BasePlane(doc, "XY")
15389: stepName = "doc.ProfileSets.Add"
15390: ps2 = doc.ProfileSets.Add()
15391: stepName = "ps2.Profiles.Add"
15392: profile3 = ps2.Profiles.Add(plane1)
15393: stepName = "profile3.Lines2d.AddBy2Points"
15394: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15395: stepName = "profile3.Lines2d.AddBy2Points"
15396: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15397: stepName = "profile3.Lines2d.AddBy2Points"
15398: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15399: stepName = "profile3.Lines2d.AddBy2Points"
15400: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15401: stepName = "profile3.Relations2d.AddKeypoint"
15402: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15403: stepName = "profile3.Relations2d.AddKeypoint"
15404: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15405: stepName = "profile3.Relations2d.AddKeypoint"
15406: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15407: stepName = "profile3.Relations2d.AddKeypoint"
15408: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15409: stepName = "profile3.Relations2d.AddFix"
15410: profile3.Relations2d.AddFix(line4)
15411: stepName = "profile3.Relations2d.AddFix"
15412: profile3.Relations2d.AddFix(line6)
15413: stepName = "profile3.Dimensions.Constraint"
15414: profile3.Dimensions.Constraint = False
15415: stepName = "profile3.Dimensions.AddLength"
15416: dimension8 = profile3.Dimensions.AddLength(line4)
15417: stepName = "profile3.Dimensions.AddLength"
15418: dimension9 = profile3.Dimensions.AddLength(line5)
15419: stepName = "profile3.End"
15420: validation10 = profile3.[End](12)
15421: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15422: stepName = "profile3.Visible"
15423: profile3.Visible = False
15424: stepName = "helpers.BodyVolume"
15425: volume11 = BodyVolume(doc)
15426: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15427: array322 = TypedArray("Profile", New Object() {profile3})
15428: model = doc.Models.AddFiniteExtrudedProtrusion(1, array322, PlaneSide(plane1, 2, 2), 0.01)
15429: stepName = "helpers.CheckFeature"
15430: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15431: stepName = "model.ExtrudedProtrusions.Item"
15432: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10b-pin"
15434: stepName = "helpers.BasePlane"
15435: plane1 = BasePlane(doc, "XY")
15436: stepName = "doc.ProfileSets.Add"
15437: ps2 = doc.ProfileSets.Add()
15438: stepName = "ps2.Profiles.Add"
15439: profile3 = ps2.Profiles.Add(plane1)
15440: stepName = "profile3.Circles2d.AddByCenterRadius"
15441: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15442: stepName = "profile3.Relations2d.AddFix"
15443: profile3.Relations2d.AddFix(circle4)
15444: stepName = "profile3.Dimensions.Constraint"
15445: profile3.Dimensions.Constraint = False
15446: stepName = "profile3.Dimensions.AddCircularDiameter"
15447: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15448: stepName = "profile3.End"
15449: validation6 = profile3.[End](12)
15450: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15451: stepName = "profile3.Visible"
15452: profile3.Visible = False
15453: stepName = "helpers.BodyVolume"
15454: volume7 = BodyVolume(doc)
15455: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15456: array323 = TypedArray("Profile", New Object() {profile3})
15457: model = doc.Models.AddFiniteExtrudedProtrusion(1, array323, PlaneSide(plane1, 2, 2), 0.02)
15458: stepName = "helpers.CheckFeature"
15459: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15460: stepName = "model.ExtrudedProtrusions.Item"
15461: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10c-block"
15463: stepName = "helpers.BasePlane"
15464: plane1 = BasePlane(doc, "XY")
15465: stepName = "doc.ProfileSets.Add"
15466: ps2 = doc.ProfileSets.Add()
15467: stepName = "ps2.Profiles.Add"
15468: profile3 = ps2.Profiles.Add(plane1)
15469: stepName = "profile3.Lines2d.AddBy2Points"
15470: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15471: stepName = "profile3.Lines2d.AddBy2Points"
15472: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15473: stepName = "profile3.Lines2d.AddBy2Points"
15474: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15475: stepName = "profile3.Lines2d.AddBy2Points"
15476: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15477: stepName = "profile3.Relations2d.AddKeypoint"
15478: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15479: stepName = "profile3.Relations2d.AddKeypoint"
15480: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15481: stepName = "profile3.Relations2d.AddKeypoint"
15482: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15483: stepName = "profile3.Relations2d.AddKeypoint"
15484: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15485: stepName = "profile3.Relations2d.AddFix"
15486: profile3.Relations2d.AddFix(line4)
15487: stepName = "profile3.Relations2d.AddFix"
15488: profile3.Relations2d.AddFix(line6)
15489: stepName = "profile3.Dimensions.Constraint"
15490: profile3.Dimensions.Constraint = False
15491: stepName = "profile3.Dimensions.AddLength"
15492: dimension8 = profile3.Dimensions.AddLength(line4)
15493: stepName = "profile3.Dimensions.AddLength"
15494: dimension9 = profile3.Dimensions.AddLength(line5)
15495: stepName = "profile3.End"
15496: validation10 = profile3.[End](12)
15497: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15498: stepName = "profile3.Visible"
15499: profile3.Visible = False
15500: stepName = "helpers.BodyVolume"
15501: volume11 = BodyVolume(doc)
15502: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15503: array324 = TypedArray("Profile", New Object() {profile3})
15504: model = doc.Models.AddFiniteExtrudedProtrusion(1, array324, PlaneSide(plane1, 2, 2), 0.01)
15505: stepName = "helpers.CheckFeature"
15506: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15507: stepName = "model.ExtrudedProtrusions.Item"
15508: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10c-pin"
15510: stepName = "helpers.BasePlane"
15511: plane1 = BasePlane(doc, "XY")
15512: stepName = "doc.ProfileSets.Add"
15513: ps2 = doc.ProfileSets.Add()
15514: stepName = "ps2.Profiles.Add"
15515: profile3 = ps2.Profiles.Add(plane1)
15516: stepName = "profile3.Circles2d.AddByCenterRadius"
15517: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15518: stepName = "profile3.Relations2d.AddFix"
15519: profile3.Relations2d.AddFix(circle4)
15520: stepName = "profile3.Dimensions.Constraint"
15521: profile3.Dimensions.Constraint = False
15522: stepName = "profile3.Dimensions.AddCircularDiameter"
15523: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15524: stepName = "profile3.End"
15525: validation6 = profile3.[End](12)
15526: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15527: stepName = "profile3.Visible"
15528: profile3.Visible = False
15529: stepName = "helpers.BodyVolume"
15530: volume7 = BodyVolume(doc)
15531: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15532: array325 = TypedArray("Profile", New Object() {profile3})
15533: model = doc.Models.AddFiniteExtrudedProtrusion(1, array325, PlaneSide(plane1, 2, 2), 0.02)
15534: stepName = "helpers.CheckFeature"
15535: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15536: stepName = "model.ExtrudedProtrusions.Item"
15537: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10d-block"
15539: stepName = "helpers.BasePlane"
15540: plane1 = BasePlane(doc, "XY")
15541: stepName = "doc.ProfileSets.Add"
15542: ps2 = doc.ProfileSets.Add()
15543: stepName = "ps2.Profiles.Add"
15544: profile3 = ps2.Profiles.Add(plane1)
15545: stepName = "profile3.Lines2d.AddBy2Points"
15546: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15547: stepName = "profile3.Lines2d.AddBy2Points"
15548: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15549: stepName = "profile3.Lines2d.AddBy2Points"
15550: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15551: stepName = "profile3.Lines2d.AddBy2Points"
15552: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15553: stepName = "profile3.Relations2d.AddKeypoint"
15554: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15555: stepName = "profile3.Relations2d.AddKeypoint"
15556: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15557: stepName = "profile3.Relations2d.AddKeypoint"
15558: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15559: stepName = "profile3.Relations2d.AddKeypoint"
15560: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15561: stepName = "profile3.Relations2d.AddFix"
15562: profile3.Relations2d.AddFix(line4)
15563: stepName = "profile3.Relations2d.AddFix"
15564: profile3.Relations2d.AddFix(line6)
15565: stepName = "profile3.Dimensions.Constraint"
15566: profile3.Dimensions.Constraint = False
15567: stepName = "profile3.Dimensions.AddLength"
15568: dimension8 = profile3.Dimensions.AddLength(line4)
15569: stepName = "profile3.Dimensions.AddLength"
15570: dimension9 = profile3.Dimensions.AddLength(line5)
15571: stepName = "profile3.End"
15572: validation10 = profile3.[End](12)
15573: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15574: stepName = "profile3.Visible"
15575: profile3.Visible = False
15576: stepName = "helpers.BodyVolume"
15577: volume11 = BodyVolume(doc)
15578: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15579: array326 = TypedArray("Profile", New Object() {profile3})
15580: model = doc.Models.AddFiniteExtrudedProtrusion(1, array326, PlaneSide(plane1, 2, 2), 0.01)
15581: stepName = "helpers.CheckFeature"
15582: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15583: stepName = "model.ExtrudedProtrusions.Item"
15584: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10d-pin"
15586: stepName = "helpers.BasePlane"
15587: plane1 = BasePlane(doc, "XY")
15588: stepName = "doc.ProfileSets.Add"
15589: ps2 = doc.ProfileSets.Add()
15590: stepName = "ps2.Profiles.Add"
15591: profile3 = ps2.Profiles.Add(plane1)
15592: stepName = "profile3.Circles2d.AddByCenterRadius"
15593: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15594: stepName = "profile3.Relations2d.AddFix"
15595: profile3.Relations2d.AddFix(circle4)
15596: stepName = "profile3.Dimensions.Constraint"
15597: profile3.Dimensions.Constraint = False
15598: stepName = "profile3.Dimensions.AddCircularDiameter"
15599: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15600: stepName = "profile3.End"
15601: validation6 = profile3.[End](12)
15602: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15603: stepName = "profile3.Visible"
15604: profile3.Visible = False
15605: stepName = "helpers.BodyVolume"
15606: volume7 = BodyVolume(doc)
15607: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15608: array327 = TypedArray("Profile", New Object() {profile3})
15609: model = doc.Models.AddFiniteExtrudedProtrusion(1, array327, PlaneSide(plane1, 2, 2), 0.02)
15610: stepName = "helpers.CheckFeature"
15611: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15612: stepName = "model.ExtrudedProtrusions.Item"
15613: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10e-block"
15615: stepName = "helpers.BasePlane"
15616: plane1 = BasePlane(doc, "XY")
15617: stepName = "doc.ProfileSets.Add"
15618: ps2 = doc.ProfileSets.Add()
15619: stepName = "ps2.Profiles.Add"
15620: profile3 = ps2.Profiles.Add(plane1)
15621: stepName = "profile3.Lines2d.AddBy2Points"
15622: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15623: stepName = "profile3.Lines2d.AddBy2Points"
15624: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15625: stepName = "profile3.Lines2d.AddBy2Points"
15626: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15627: stepName = "profile3.Lines2d.AddBy2Points"
15628: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15629: stepName = "profile3.Relations2d.AddKeypoint"
15630: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15631: stepName = "profile3.Relations2d.AddKeypoint"
15632: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15633: stepName = "profile3.Relations2d.AddKeypoint"
15634: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15635: stepName = "profile3.Relations2d.AddKeypoint"
15636: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15637: stepName = "profile3.Relations2d.AddFix"
15638: profile3.Relations2d.AddFix(line4)
15639: stepName = "profile3.Relations2d.AddFix"
15640: profile3.Relations2d.AddFix(line6)
15641: stepName = "profile3.Dimensions.Constraint"
15642: profile3.Dimensions.Constraint = False
15643: stepName = "profile3.Dimensions.AddLength"
15644: dimension8 = profile3.Dimensions.AddLength(line4)
15645: stepName = "profile3.Dimensions.AddLength"
15646: dimension9 = profile3.Dimensions.AddLength(line5)
15647: stepName = "profile3.End"
15648: validation10 = profile3.[End](12)
15649: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15650: stepName = "profile3.Visible"
15651: profile3.Visible = False
15652: stepName = "helpers.BodyVolume"
15653: volume11 = BodyVolume(doc)
15654: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15655: array328 = TypedArray("Profile", New Object() {profile3})
15656: model = doc.Models.AddFiniteExtrudedProtrusion(1, array328, PlaneSide(plane1, 2, 2), 0.01)
15657: stepName = "helpers.CheckFeature"
15658: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15659: stepName = "model.ExtrudedProtrusions.Item"
15660: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10e-pin"
15662: stepName = "helpers.BasePlane"
15663: plane1 = BasePlane(doc, "XY")
15664: stepName = "doc.ProfileSets.Add"
15665: ps2 = doc.ProfileSets.Add()
15666: stepName = "ps2.Profiles.Add"
15667: profile3 = ps2.Profiles.Add(plane1)
15668: stepName = "profile3.Circles2d.AddByCenterRadius"
15669: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15670: stepName = "profile3.Relations2d.AddFix"
15671: profile3.Relations2d.AddFix(circle4)
15672: stepName = "profile3.Dimensions.Constraint"
15673: profile3.Dimensions.Constraint = False
15674: stepName = "profile3.Dimensions.AddCircularDiameter"
15675: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15676: stepName = "profile3.End"
15677: validation6 = profile3.[End](12)
15678: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15679: stepName = "profile3.Visible"
15680: profile3.Visible = False
15681: stepName = "helpers.BodyVolume"
15682: volume7 = BodyVolume(doc)
15683: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15684: array329 = TypedArray("Profile", New Object() {profile3})
15685: model = doc.Models.AddFiniteExtrudedProtrusion(1, array329, PlaneSide(plane1, 2, 2), 0.02)
15686: stepName = "helpers.CheckFeature"
15687: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15688: stepName = "model.ExtrudedProtrusions.Item"
15689: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10f-block"
15691: stepName = "helpers.BasePlane"
15692: plane1 = BasePlane(doc, "XY")
15693: stepName = "doc.ProfileSets.Add"
15694: ps2 = doc.ProfileSets.Add()
15695: stepName = "ps2.Profiles.Add"
15696: profile3 = ps2.Profiles.Add(plane1)
15697: stepName = "profile3.Lines2d.AddBy2Points"
15698: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15699: stepName = "profile3.Lines2d.AddBy2Points"
15700: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15701: stepName = "profile3.Lines2d.AddBy2Points"
15702: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15703: stepName = "profile3.Lines2d.AddBy2Points"
15704: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15705: stepName = "profile3.Relations2d.AddKeypoint"
15706: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15707: stepName = "profile3.Relations2d.AddKeypoint"
15708: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15709: stepName = "profile3.Relations2d.AddKeypoint"
15710: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15711: stepName = "profile3.Relations2d.AddKeypoint"
15712: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15713: stepName = "profile3.Relations2d.AddFix"
15714: profile3.Relations2d.AddFix(line4)
15715: stepName = "profile3.Relations2d.AddFix"
15716: profile3.Relations2d.AddFix(line6)
15717: stepName = "profile3.Dimensions.Constraint"
15718: profile3.Dimensions.Constraint = False
15719: stepName = "profile3.Dimensions.AddLength"
15720: dimension8 = profile3.Dimensions.AddLength(line4)
15721: stepName = "profile3.Dimensions.AddLength"
15722: dimension9 = profile3.Dimensions.AddLength(line5)
15723: stepName = "profile3.End"
15724: validation10 = profile3.[End](12)
15725: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15726: stepName = "profile3.Visible"
15727: profile3.Visible = False
15728: stepName = "helpers.BodyVolume"
15729: volume11 = BodyVolume(doc)
15730: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15731: array330 = TypedArray("Profile", New Object() {profile3})
15732: model = doc.Models.AddFiniteExtrudedProtrusion(1, array330, PlaneSide(plane1, 2, 2), 0.01)
15733: stepName = "helpers.CheckFeature"
15734: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15735: stepName = "model.ExtrudedProtrusions.Item"
15736: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10f-pin"
15738: stepName = "helpers.BasePlane"
15739: plane1 = BasePlane(doc, "XY")
15740: stepName = "doc.ProfileSets.Add"
15741: ps2 = doc.ProfileSets.Add()
15742: stepName = "ps2.Profiles.Add"
15743: profile3 = ps2.Profiles.Add(plane1)
15744: stepName = "profile3.Circles2d.AddByCenterRadius"
15745: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15746: stepName = "profile3.Relations2d.AddFix"
15747: profile3.Relations2d.AddFix(circle4)
15748: stepName = "profile3.Dimensions.Constraint"
15749: profile3.Dimensions.Constraint = False
15750: stepName = "profile3.Dimensions.AddCircularDiameter"
15751: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15752: stepName = "profile3.End"
15753: validation6 = profile3.[End](12)
15754: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15755: stepName = "profile3.Visible"
15756: profile3.Visible = False
15757: stepName = "helpers.BodyVolume"
15758: volume7 = BodyVolume(doc)
15759: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15760: array331 = TypedArray("Profile", New Object() {profile3})
15761: model = doc.Models.AddFiniteExtrudedProtrusion(1, array331, PlaneSide(plane1, 2, 2), 0.02)
15762: stepName = "helpers.CheckFeature"
15763: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15764: stepName = "model.ExtrudedProtrusions.Item"
15765: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10g-block"
15767: stepName = "helpers.BasePlane"
15768: plane1 = BasePlane(doc, "XY")
15769: stepName = "doc.ProfileSets.Add"
15770: ps2 = doc.ProfileSets.Add()
15771: stepName = "ps2.Profiles.Add"
15772: profile3 = ps2.Profiles.Add(plane1)
15773: stepName = "profile3.Lines2d.AddBy2Points"
15774: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15775: stepName = "profile3.Lines2d.AddBy2Points"
15776: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15777: stepName = "profile3.Lines2d.AddBy2Points"
15778: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15779: stepName = "profile3.Lines2d.AddBy2Points"
15780: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15781: stepName = "profile3.Relations2d.AddKeypoint"
15782: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15783: stepName = "profile3.Relations2d.AddKeypoint"
15784: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15785: stepName = "profile3.Relations2d.AddKeypoint"
15786: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15787: stepName = "profile3.Relations2d.AddKeypoint"
15788: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15789: stepName = "profile3.Relations2d.AddFix"
15790: profile3.Relations2d.AddFix(line4)
15791: stepName = "profile3.Relations2d.AddFix"
15792: profile3.Relations2d.AddFix(line6)
15793: stepName = "profile3.Dimensions.Constraint"
15794: profile3.Dimensions.Constraint = False
15795: stepName = "profile3.Dimensions.AddLength"
15796: dimension8 = profile3.Dimensions.AddLength(line4)
15797: stepName = "profile3.Dimensions.AddLength"
15798: dimension9 = profile3.Dimensions.AddLength(line5)
15799: stepName = "profile3.End"
15800: validation10 = profile3.[End](12)
15801: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15802: stepName = "profile3.Visible"
15803: profile3.Visible = False
15804: stepName = "helpers.BodyVolume"
15805: volume11 = BodyVolume(doc)
15806: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15807: array332 = TypedArray("Profile", New Object() {profile3})
15808: model = doc.Models.AddFiniteExtrudedProtrusion(1, array332, PlaneSide(plane1, 2, 2), 0.01)
15809: stepName = "helpers.CheckFeature"
15810: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15811: stepName = "model.ExtrudedProtrusions.Item"
15812: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10g-pin"
15814: stepName = "helpers.BasePlane"
15815: plane1 = BasePlane(doc, "XY")
15816: stepName = "doc.ProfileSets.Add"
15817: ps2 = doc.ProfileSets.Add()
15818: stepName = "ps2.Profiles.Add"
15819: profile3 = ps2.Profiles.Add(plane1)
15820: stepName = "profile3.Circles2d.AddByCenterRadius"
15821: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
15822: stepName = "profile3.Relations2d.AddFix"
15823: profile3.Relations2d.AddFix(circle4)
15824: stepName = "profile3.Dimensions.Constraint"
15825: profile3.Dimensions.Constraint = False
15826: stepName = "profile3.Dimensions.AddCircularDiameter"
15827: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
15828: stepName = "profile3.End"
15829: validation6 = profile3.[End](12)
15830: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
15831: stepName = "profile3.Visible"
15832: profile3.Visible = False
15833: stepName = "helpers.BodyVolume"
15834: volume7 = BodyVolume(doc)
15835: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15836: array333 = TypedArray("Profile", New Object() {profile3})
15837: model = doc.Models.AddFiniteExtrudedProtrusion(1, array333, PlaneSide(plane1, 2, 2), 0.02)
15838: stepName = "helpers.CheckFeature"
15839: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15840: stepName = "model.ExtrudedProtrusions.Item"
15841: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "D09a-D09-part"
15843: stepName = "helpers.BasePlane"
15844: plane1 = BasePlane(doc, "XY")
15845: stepName = "doc.ProfileSets.Add"
15846: ps2 = doc.ProfileSets.Add()
15847: stepName = "ps2.Profiles.Add"
15848: profile3 = ps2.Profiles.Add(plane1)
15849: stepName = "profile3.Lines2d.AddBy2Points"
15850: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15851: stepName = "profile3.Lines2d.AddBy2Points"
15852: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15853: stepName = "profile3.Lines2d.AddBy2Points"
15854: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15855: stepName = "profile3.Lines2d.AddBy2Points"
15856: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15857: stepName = "profile3.Relations2d.AddKeypoint"
15858: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15859: stepName = "profile3.Relations2d.AddKeypoint"
15860: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15861: stepName = "profile3.Relations2d.AddKeypoint"
15862: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15863: stepName = "profile3.Relations2d.AddKeypoint"
15864: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15865: stepName = "profile3.Relations2d.AddFix"
15866: profile3.Relations2d.AddFix(line4)
15867: stepName = "profile3.Relations2d.AddFix"
15868: profile3.Relations2d.AddFix(line6)
15869: stepName = "profile3.Dimensions.Constraint"
15870: profile3.Dimensions.Constraint = False
15871: stepName = "profile3.Dimensions.AddLength"
15872: dimension8 = profile3.Dimensions.AddLength(line4)
15873: stepName = "profile3.Dimensions.AddLength"
15874: dimension9 = profile3.Dimensions.AddLength(line5)
15875: stepName = "profile3.End"
15876: validation10 = profile3.[End](12)
15877: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15878: stepName = "profile3.Visible"
15879: profile3.Visible = False
15880: stepName = "helpers.BodyVolume"
15881: volume11 = BodyVolume(doc)
15882: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15883: array334 = TypedArray("Profile", New Object() {profile3})
15884: model = doc.Models.AddFiniteExtrudedProtrusion(1, array334, PlaneSide(plane1, 2, 2), 0.01)
15885: stepName = "helpers.CheckFeature"
15886: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15887: stepName = "model.ExtrudedProtrusions.Item"
15888: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "D09b-D09-part"
15890: stepName = "helpers.BasePlane"
15891: plane1 = BasePlane(doc, "XY")
15892: stepName = "doc.ProfileSets.Add"
15893: ps2 = doc.ProfileSets.Add()
15894: stepName = "ps2.Profiles.Add"
15895: profile3 = ps2.Profiles.Add(plane1)
15896: stepName = "profile3.Lines2d.AddBy2Points"
15897: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
15898: stepName = "profile3.Lines2d.AddBy2Points"
15899: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
15900: stepName = "profile3.Lines2d.AddBy2Points"
15901: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
15902: stepName = "profile3.Lines2d.AddBy2Points"
15903: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
15904: stepName = "profile3.Relations2d.AddKeypoint"
15905: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
15906: stepName = "profile3.Relations2d.AddKeypoint"
15907: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
15908: stepName = "profile3.Relations2d.AddKeypoint"
15909: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
15910: stepName = "profile3.Relations2d.AddKeypoint"
15911: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
15912: stepName = "profile3.Relations2d.AddFix"
15913: profile3.Relations2d.AddFix(line4)
15914: stepName = "profile3.Relations2d.AddFix"
15915: profile3.Relations2d.AddFix(line6)
15916: stepName = "profile3.Dimensions.Constraint"
15917: profile3.Dimensions.Constraint = False
15918: stepName = "profile3.Dimensions.AddLength"
15919: dimension8 = profile3.Dimensions.AddLength(line4)
15920: stepName = "profile3.Dimensions.AddLength"
15921: dimension9 = profile3.Dimensions.AddLength(line5)
15922: stepName = "profile3.End"
15923: validation10 = profile3.[End](12)
15924: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
15925: stepName = "profile3.Visible"
15926: profile3.Visible = False
15927: stepName = "helpers.BodyVolume"
15928: volume11 = BodyVolume(doc)
15929: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
15930: array335 = TypedArray("Profile", New Object() {profile3})
15931: model = doc.Models.AddFiniteExtrudedProtrusion(1, array335, PlaneSide(plane1, 2, 2), 0.01)
15932: stepName = "helpers.CheckFeature"
15933: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
15934: stepName = "model.ExtrudedProtrusions.Item"
15935: feature12 = model.ExtrudedProtrusions.Item(1)
            Case Else
15937: Throw New Exception("No emitted design: " & id)
        End Select
        Catch ex As Exception
15940: If flangeDiagnosticText <> "" Then LogMessage(id & ": " & flangeDiagnosticText)
15941: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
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
15952: Return ConvertLibrary(DirectCast(library, System.Runtime.InteropServices.ComTypes.ITypeLib))
    End Function
    Public Shared Function ConvertLibrary(ByVal library As System.Runtime.InteropServices.ComTypes.ITypeLib) As System.Reflection.Assembly
15955: Dim name As String = System.Runtime.InteropServices.Marshal.GetTypeLibName(library)
15956: If Cache.ContainsKey(name) Then Return Cache(name)
15957: Dim converter As New System.Runtime.InteropServices.TypeLibConverter()
15958: Dim result As System.Reflection.Assembly = converter.ConvertTypeLibToAssembly(library, "Interop." & name & ".dll", System.Runtime.InteropServices.TypeLibImporterFlags.None, New InteropSink(), Nothing, Nothing, "Interop." & name, Nothing)
        Cache.Add(name, result)
15960: Return result
    End Function
End Class

'@
Add-Type -TypeDefinition $source -Language VisualBasic -ReferencedAssemblies 'System.dll','System.Core.dll','Microsoft.VisualBasic.dll','System.Web.Extensions.dll'
[SolidEdgeFixtureBuilder]::DiagnoseFlange($OutputFolder)
