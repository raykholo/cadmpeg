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
    Public Const BuilderVersion As String = "2026.11.23.3"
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
    Private Sub CheckAssembly(ByVal doc As Object, ByVal components As Integer, ByVal relations As Integer, ByVal joints As Integer)
942: Dim misses As New List(Of String)()
        CompareNumber(misses,"assembly components",doc.Occurrences.Count,components,0)
        CompareNumber(misses,"assembly relationships",doc.Relations3d.Count,relations,0)
        CompareNumber(misses,"assembly joints",jointRecords.Count,joints,0)
946: If misses.Count>0 Then
947: Dim ex As New Exception(String.Join("; ",misses.ToArray()))
            ex.Data("ExpectationMismatch")=True
            Throw ex
        End If
    End Sub

    Private Function CurvedEdgeAt(ByVal model As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal tx As Double, ByVal ty As Double, ByVal tz As Double) As Object
954: Dim matches As New List(Of Object)()
955: Dim edges As Object=model.Body.Edges(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(edges.Count)
957: Dim edge As Object=edges.Item(i)
958: If Not CBool(edge.IsClosed) Then Continue For
959: Dim points() As Double={x,y,z}, guess(0), deviations(0), parameters(0), evaluated(2), tangent(2) As Double
960: Dim flags(0) As Integer
            deviations(0)=0.0000001
962: edge.GetParamAtPoint(1,points,guess,deviations,parameters,flags)
963: edge.GetPointAtParam(1,parameters,evaluated)
964: edge.GetTangent(1,parameters,tangent)
965: Dim distance As Double=Math.Sqrt((evaluated(0)-x)^2+(evaluated(1)-y)^2+(evaluated(2)-z)^2)
966: Dim norm As Double=Math.Sqrt(tangent(0)^2+tangent(1)^2+tangent(2)^2)*Math.Sqrt(tx^2+ty^2+tz^2)
967: If flags(0)=0 AndAlso distance<0.0000001 AndAlso norm>0 AndAlso Math.Abs(tangent(0)*tx+tangent(1)*ty+tangent(2)*tz)/norm>0.999999 Then matches.Add(edge)
        Next
969: Return Unique(matches,"closed curved edge")
    End Function
    Private Sub SuppressOccurrence(ByVal occurrence As Object, ByVal suppress As Boolean)
972: Dim variable As Object=If(CBool(occurrence.HasSuppressionVariable()),occurrence.GetSuppressionVariable(),occurrence.AddSuppressionVariable())
        variable.Suppress=suppress
974: If CBool(variable.Suppress)<>suppress Then Throw New Exception("Occurrence suppression did not persist")
    End Sub
    Private Sub AssemblyState(ByVal doc As Object, ByVal occurrences As Array, ByVal name As String, ByVal active As String, ByVal modelState As Boolean)
977: BlankProperties(doc)
        doc.Save()
979: If modelState Then
            stepName="CreateFamilyFile"
            doc.CreateFamilyFile("master",name,False)
982: Dim members As Object=doc.AssemblyFamilyMembers
            stepName="Family.ActivateMember/second"
            members.ActivateMember(name)
            For Each occurrence As Object In occurrences
                stepName="Family.ExcludeObject"
                members.Item(name).ExcludeObject(occurrence)
            Next
            stepName="Family.ActivateMember/final"
            members.ActivateMember(active)
991: If CStr(members.ActiveMember)<>active Then Throw New Exception("Assembly member activation did not persist")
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
1005: If CBool(occurrence.Visible)<>(active="Default") Then Throw New Exception("View representation visibility did not persist")
            Next
        End If
    End Sub

    Private Function MultiFlange(ByVal doc As Object, ByVal model As Object, ByVal payload As String, ByVal thickness As Double, ByVal radius As Double, ByVal neutral As Double) As Object
1011: Dim serializer As New JavaScriptSerializer(),settings As Object=serializer.DeserializeObject(payload)
1012: Dim originalLow(2),originalHigh(2) As Double:model.Body.GetExactRange(originalLow,originalHigh)
1013: If settings.ContainsKey("bend_radius") Then radius=CDbl(settings("bend_radius"))/1000
        For Each selector As Object In settings("edges")
            stepName="multi-edge MultiEdgeFlanges.Add"
1016: Dim geometry As Object=selector("edge"),point As Object=geometry("through")
1017: Dim edge As Object=EdgeAt(model,CDbl(point(0))/1000,CDbl(point(1))/1000,CDbl(point(2))/1000,"XYZ".IndexOf(CStr(geometry("dir"))))
1018: Dim before As Double=BodyVolume(doc),m As Object=System.Reflection.Missing.Value
1019: Dim feature As Object=InvokeMultiEdgeFlange(model.MultiEdgeFlanges,New Object(){1,New Object(){edge},If(CStr(settings("direction"))="+Z",2,1),CDbl(settings("height"))/1000,m,m,ApiConstant("FeaturePropertyConstants","igOutsideDimension"),m,m,m,m,m,m,m,m,CDbl(settings("angle"))*Math.PI/180,134,m,m,m,m,m,m,m,m,m})
            CheckFeature(doc,feature,before,"add","multi flange edge",False)
1021: Dim grownLow(2),grownHigh(2) As Double:model.Body.GetExactRange(grownLow,grownHigh)
1022: Dim z1 As Double=grownLow(2),z2 As Double=grownHigh(2)
1023: If CStr(settings("direction"))="+Z" AndAlso (z2<=originalHigh(2)+0.0000001 OrElse z1<originalLow(2)-0.0000001) Then Throw New Exception("Multi-edge flange direction differs from +Z")
1024: Dim relief As String=If(settings.ContainsKey("bend_relief"),CStr(settings("bend_relief")),"default")
1025: Dim width As Double=-1
1026: If settings.ContainsKey("bend_relief_width") AndAlso Not TypeOf settings("bend_relief_width") Is String Then width=CDbl(settings("bend_relief_width"))/1000
1027: If relief<>"default" OrElse width>=0 Then FlangeRelief(feature,relief,width,-1)
        Next
        stepName="CloseCorners.Add/base thickness edge"
1030: Dim input As Object=EdgeAt(model,originalHigh(0)-radius-thickness,originalHigh(1)-radius-thickness,(originalLow(2)+originalHigh(2))/2,2)
1031: Dim treatment As Integer
        Select Case CStr(settings("corner_relief"))
        Case "round":treatment=5
        Case "square":treatment=8
        Case "tear":treatment=4
        Case Else:Throw New Exception("Unknown corner relief shape")
        End Select
1038: Dim size As Double=CDbl(settings("corner_relief_size"))/1000,gap As Double=CDbl(settings("corner_gap"))/1000
1039: Dim previous As Double=BodyVolume(doc)
1040: Dim corner As Object=ApiType("CloseCorners").GetMethod("Add").Invoke(model.CloseCorners,New Object(){input,1,treatment,size,gap,0.5,0.0,size,Math.PI/4})
1041: If CInt(corner.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Corner relief Status=" & corner.Status)
        CheckFeature(doc,corner,previous,"change","corner relief",False)
1043: If CInt(corner.TreatmentType)<>treatment OrElse Math.Abs(CDbl(corner.CornerGap)-gap)>0.000000001 Then Throw New Exception("Corner relief type/gap differs from recipe")
1044: If treatment=5 AndAlso Math.Abs(CDbl(corner.TreatmentDiameter)-size)>0.000000001 Then Throw New Exception("Corner relief diameter differs from recipe")
1045: If treatment=8 AndAlso Math.Abs(CDbl(corner.SquareSize)-size)>0.000000001 Then Throw New Exception("Square corner relief size differs from recipe")
1046: Return corner
    End Function

    Private Function MakeHem(ByVal doc As Object, ByVal model As Object, ByVal kind As String, ByVal direction As String, ByVal gap As Double, ByVal length As Double, ByVal thickness As Double, ByVal neutral As Double) As Object
        stepName="Hems.Add"
1051: Dim low(2),high(2) As Double:model.Body.GetExactRange(low,high)
1052: Dim y As Double=If(direction="-Y",high(1)-thickness,high(1))
1053: Dim edge As Object=EdgeAt(model,(low(0)+high(0))/2,y,high(2),0)
1054: Dim radius As Double,straight As Double,hemType As Integer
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
1066: Throw New Exception("Unknown hem type " & kind)
        End Select
1068: If radius<=0 OrElse straight<=0 Then Throw New Exception("Invalid hem radius or straight length")
1069: Dim method As System.Reflection.MethodInfo=ApiType("Hems").GetMethod("Add")
1070: Dim args As Object()={edge,hemType,radius,straight,9,11,14,thickness/2,4*thickness,1.5*Math.PI,0.0,thickness,thickness,neutral}
1071: Dim feature As Object=method.Invoke(model.Hems,BindFlangeArguments(method,args))
1072: If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Hem feature Status=" & feature.Status & "; type=" & hemType & ", radius=" & radius & ", straight=" & straight)
1073: Dim afterLow(2),afterHigh(2) As Double:model.Body.GetExactRange(afterLow,afterHigh)
1074: If direction="-Y" AndAlso afterHigh(1)>high(1)+0.0000001 Then Throw New Exception("Hem grew in +Y; expected -Y")
1075: If direction="+Y" AndAlso afterHigh(1)<=high(1)+0.0000001 Then Throw New Exception("Hem did not grow in +Y")
1076: Return feature
    End Function

    Private Function UpperFlangeBounds(ByVal model As Object) As Double()
1080: Dim bodyLow(2),bodyHigh(2) As Double
        model.Body.GetExactRange(bodyLow,bodyHigh)
1082: Dim matches As New List(Of Double())(),faces As Object=model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(faces.Count)
1084: Dim low(2),high(2) As Double
            faces.Item(i).GetRange(low,high)
1086: If Math.Abs(low(1)-bodyHigh(1))<0.0000001 AndAlso Math.Abs(high(1)-bodyHigh(1))<0.0000001 AndAlso high(2)>0.01 AndAlso high(0)-low(0)>0.0000001 Then matches.Add(New Double(){low(0),high(0)})
        Next
1088: If matches.Count<>1 Then Throw New Exception("Partial flange outer face expected one match; measured " & matches.Count)
1089: Return matches(0)
    End Function
    Private Sub PartialFlange(ByVal doc As Object, ByVal model As Object, ByVal firstOffset As Double, ByVal width As Double, ByVal secondOffset As Double)
        stepName="partial flange extent"
        ' The extent was set in the MultiEdgeFlanges.Add call (this edge type has no editable width variables); read it
        ' back from the faces of the body: the flange's outer face must span the requested x range.
1095: Dim low(2),high(2) As Double:model.Body.GetExactRange(low,high)
1096: Dim span As Double=high(0)-low(0)
1097: Dim wantedHigh As Double=If(width>=0,firstOffset+width,span-secondOffset)
1098: Dim actual() As Double=UpperFlangeBounds(model)
1099: If Math.Abs(actual(0)-(low(0)+firstOffset))>0.0000001 OrElse Math.Abs(actual(1)-(low(0)+wantedHigh))>0.0000001 Then Throw New Exception("Partial flange X bounds: measured " & actual(0)*1000 & "," & actual(1)*1000 & "; expected " & (low(0)+firstOffset)*1000 & "," & (low(0)+wantedHigh)*1000 & " mm")
        ' CheckFeature already gated the Status and the volume. Installed 2026 CE sometimes raises E_FAIL when a feature's
        ' Status is read right after the add, so this second read is best effort: the face bounds above are the gate.
1102: Dim healthy As Integer = -1
        For attempt As Integer = 1 To 3
            Try
                healthy = CInt(model.MultiEdgeFlanges.Item(model.MultiEdgeFlanges.Count).Status)
                Exit For
            Catch ex As Exception
                LogMessage("Partial flange Status unreadable (attempt " & CStr(attempt) & "): " & SafeError(ex))
                System.Threading.Thread.Sleep(300)
            End Try
        Next
1112: If healthy <> -1 AndAlso healthy <> CInt(ApiConstant("FeatureStatusConstants","igFeatureOK")) Then Throw New Exception("Partial flange edit left an unhealthy feature")
    End Sub
    Private Sub MakeFlatPattern(ByVal doc As Object, ByVal model As Object)
        stepName="FlatPatternModels.Add"
1116: Dim flat As Object=doc.FlatPatternModels.Add(model)
1117: Dim edge As Object=EdgeAt(model,0.05,0,0,0)
1118: Dim face As Object=FaceAt(model,0.05,0.03,0.002,0,0,1)
1119: Dim method As System.Reflection.MethodInfo=ApiType("FlatPatterns").GetMethod("Add")
        stepName="FlatPatterns.Add"
1121: Dim feature As Object=method.Invoke(flat.FlatPatterns,New Object(){edge,face,edge.StartVertex,0})
1122: If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Flat pattern feature Status=" & feature.Status)
1123: Dim low(2),high(2) As Double
        flat.Body.GetExactRange(low,high)
1125: If (high(0)-low(0))*(high(1)-low(1))*(high(2)-low(2))<=0 Then Throw New Exception("Flat pattern has no solid bounds")
        model.MakeActive()
1127: If Not CBool(model.IsModelActive) Then Throw New Exception("Folded model did not reactivate")
    End Sub

    Private contourNote As String = ""
    Private Function InvokeTyped(ByVal owner As Object, ByVal typeName As String, ByVal member As String, ByVal values As Object()) As Object
1132: Dim method As System.Reflection.MethodInfo = ApiType(typeName).GetMethod(member)
1133: If method Is Nothing Then Throw New Exception("Installed " & typeName & "." & member & " signature missing")
1134: If method.GetParameters().Length <> values.Length Then Throw New Exception(typeName & "." & member & " has " & CStr(method.GetParameters().Length) & " parameters; expected " & CStr(values.Length))
1135: Return method.Invoke(owner, BindFlangeArguments(method, values))
    End Function
    ' Contour flange as the first feature. The L profile is the outer face when the thickness goes to the inside of the
    ' corner and the inner face when it goes to the outside; both cross sections are computed here from the legs, the
    ' bend radius and the thickness, and the measured volume and bounds must equal one of them. Real z87 run
    ' (2026-11-22): thickness inside gave 6171.327 mm3 and bounds x 0..50, z 0..30; outside 6491.327 and z -2..30, x to 52.
    Private Sub CheckContourBase(ByVal doc As Object, ByVal model As Object, ByVal legA As Double, ByVal legB As Double, ByVal width As Double, ByVal thickness As Double, ByVal radius As Double)
        stepName="contour flange geometry"
1143: Dim measured As Double=ExactVolume(model.Body)
1144: Dim bend As Double=(Math.PI/2)*(radius+thickness/2)
1145: Dim inside As Double=width*thickness*((legA-radius-thickness)+(legB-radius-thickness)+bend)
1146: Dim outside As Double=width*thickness*((legA-radius)+(legB-radius)+bend)
1147: Dim low(2),high(2) As Double:model.Body.GetExactRange(low,high)
1148: Dim insideBox As Boolean=Math.Abs(low(2))<0.0000001 AndAlso Math.Abs(high(0)-legA)<0.0000001
1149: Dim outsideBox As Boolean=Math.Abs(low(2)+thickness)<0.0000001 AndAlso Math.Abs(high(0)-legA-thickness)<0.0000001
1150: If insideBox AndAlso Math.Abs(measured-inside)<=inside*0.0001 Then
            contourNote="thickness inside the corner"
        ElseIf outsideBox AndAlso Math.Abs(measured-outside)<=outside*0.0001 Then
            contourNote="thickness outside the corner"
        Else
1155: Throw New Exception("Contour flange volume " & CStr(measured*1000000000.0) & " mm3 matches neither side of the L: inside " & CStr(inside*1000000000.0) & ", outside " & CStr(outside*1000000000.0))
        End If
1157: If Math.Abs(high(1)-low(1)-width)>0.0000001 Then Throw New Exception("Contour flange width " & CStr((high(1)-low(1))*1000) & " mm; expected " & CStr(width*1000))
        LogMessage("Contour flange: " & contourNote)
    End Sub
    ' The flange's bend: the first of its two cylindrical faces (inner and outer). Unbends.Add takes one bend face and
    ' unfolds the whole bend (real run: S11a volume 15390.619, flat y to 76.953).
    Private Function BendFace(ByVal model As Object) As Object
        stepName="bend face lookup"
1164: Dim found As New List(Of Object)()
1165: Dim faces As Object=model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(faces.Count)
1167: Dim face As Object=faces.Item(i)
1168: If IsBendFace(face) Then found.Add(face)
        Next
1170: If found.Count<>2 Then Throw New Exception("Expected the inner and outer bend face of one bend; found " & CStr(found.Count))
1171: Return found(0)
    End Function
    Private Function IsBendFace(ByVal face As Object) As Boolean
1174: Dim low(2),high(2) As Double
1175: face.GetRange(low,high)
1176: Dim spans As Integer=0
        For k As Integer=0 To 2
1178: If high(k)-low(k)>0.0000001 Then spans+=1
        Next
        ' a planar face of this part is flat in one axis; a bend face is curved in two
1181: Dim a1 As Double=high(1)-low(1),a2 As Double=high(2)-low(2),a0 As Double=high(0)-low(0)
1182: Return spans=3 OrElse (spans=2 AndAlso a0>0.0000001 AndAlso a1>0.0000001 AndAlso a2>0.0000001)
    End Function

    Private Function ParametricPlate(ByVal doc As Object, ByVal name As String, ByVal width As Double, ByVal height As Double, ByVal distance As Double, ByVal expression As String) As Object
        stepName="Variables.Add/plate_w"
1187: Dim variable As Object=doc.Variables.Add(name,width.ToString("R",Globalization.CultureInfo.InvariantCulture) & " mm",1)
1188: Dim profile As Object=doc.ProfileSets.Add().Profiles.Add(BasePlane(doc,"XY"))
1189: Dim points As Double(,)={{-width/2000,-height/2000},{width/2000,-height/2000},{width/2000,height/2000},{-width/2000,height/2000}}
1190: Dim lines(3) As Object
        For i As Integer=0 To 3
1192: Dim j As Integer=(i+1) Mod 4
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
1204: Dim dimension As Object=profile.Dimensions.AddLength(lines(0))
        dimension.Value=width/1000
        dimension.Formula=name
1207: If CInt(profile.End(1))<>0 Then Throw New Exception("Parametric rectangle invalid")
1208: Dim profiles As Array=TypedArray("Profile",New Object(){profile})
1209: Dim model As Object=doc.Models.AddFiniteExtrudedProtrusion(1,profiles,PlaneSide(profile.Plane,2,2),distance/1000)
        stepName="depth variable query"
1211: Dim variables As Object=doc.Variables.Query("*")
1212: Dim bound As Integer=0
        For i As Integer=1 To CInt(variables.Count)
1214: Dim candidate As Object=variables.Item(i)
            Try
1216: Dim variableName As String=CStr(doc.Variables.GetName(candidate))
1217: If variableName<>name AndAlso Math.Abs(CDbl(candidate.Value)-distance/1000)<0.000000001 Then
1218: candidate.Formula=expression
1219: If CStr(candidate.Formula).Replace(" ","").ToLowerInvariant()<>expression.Replace(" ","").ToLowerInvariant() Then Throw New Exception("Depth formula did not persist")
                    bound+=1
                End If
            Catch ex As System.MissingMemberException
                ' Query can include non-numeric table rows; those cannot be depth dimensions.
            End Try
        Next
1226: If bound<>1 Then Throw New Exception("Depth expression expected one dimension; bound " & bound)
1227: If Math.Abs(CDbl(variable.Value)-width/1000)>0.000000001 OrElse CStr(dimension.Formula).ToLowerInvariant()<>name.ToLowerInvariant() Then Throw New Exception("Native width parameter binding differs from recipe")
1228: Return model
    End Function

    Private Sub FlangeRelief(ByVal feature As Object, ByVal relief As String, ByVal width As Double, ByVal depth As Double)
1232: If relief<>"default" Then
1233: Dim value As Integer=ApiConstant("FlangeFeatureConstants",If(relief="round","seFlangeBendReliefRound","seFlangeBendReliefSquare"))
            stepName="FlangeRelief/Type"
            feature.BendReliefType=value
1236: If CInt(feature.BendReliefType)<>value Then Throw New Exception("Flange relief type did not persist")
        End If
1238: If width>=0 Then
            stepName="FlangeRelief/UseGlobalWidth"
            feature.UseGlobalBendReliefWidth=False
            stepName="FlangeRelief/Width"
            feature.BendReliefWidth=width
1243: If Math.Abs(CDbl(feature.BendReliefWidth)-width)>0.00000001 Then Throw New Exception("Flange relief width did not persist")
        End If
1245: If depth>=0 Then
            feature.UseGlobalBendReliefDepth=False
            stepName="FlangeRelief/Depth"
            feature.BendReliefDepth=depth
1249: If Math.Abs(CDbl(feature.BendReliefDepth)-depth)>0.00000001 Then Throw New Exception("Flange relief depth did not persist")
        End If
1251: If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Flange relief edit left unhealthy feature Status=" & feature.Status)
    End Sub

    Private Sub ApplyAppearance(ByVal doc As Object, ByVal target As Object, ByVal color As String, ByVal kind As String)
        stepName="FaceStyles.Add"
1256: Dim parent As String = ""
1257: Dim style As Object=Nothing
        Try
            style=doc.FaceStyles.Item("FixtureBuilderSE_" & color)
        Catch ex As Exception
            style=doc.FaceStyles.Add("FixtureBuilderSE_" & color,parent)
        End Try
1263: Dim red As Single = If(color = "red", CSng(1), CSng(0)), blue As Single = If(color = "blue", CSng(1), CSng(0))
1264: Dim green As Single = If(color = "green", CSng(1), CSng(0))
        stepName="FaceStyle.SetDiffuse"
        style.SetDiffuse(red, green, blue)
        stepName="ApplyAppearance/" & kind
1268: If kind = "model" Then
            ApiType("Body").GetProperty("Style").SetValue(target.Body, style, Nothing)
        ElseIf kind = "occurrence" Then
            ApiType("Occurrence").GetProperty("FaceStyle").SetValue(target, style, Nothing)
        Else
            ApiType("Face").GetProperty("Style").SetValue(target, style, Nothing)
        End If
1275: Dim assigned As Object
1276: If kind="model" Then
            assigned=ApiType("Body").GetProperty("Style").GetValue(target.Body,Nothing)
        ElseIf kind="occurrence" Then
            assigned=ApiType("Occurrence").GetProperty("FaceStyle").GetValue(target,Nothing)
        Else
            assigned=ApiType("Face").GetProperty("Style").GetValue(target,Nothing)
        End If
1283: Dim r, g, b As Single
        assigned.GetDiffuse(r,g,b)
1285: If Math.Abs(r-red) > 0.00001 OrElse Math.Abs(g-green) > 0.00001 OrElse Math.Abs(b-blue) > 0.00001 Then Throw New Exception("Appearance did not retain requested RGB")
    End Sub

    Private Function Dependency(ByVal id As String) As String
        Try
1290: Dim filename As String = Path.Combine(RunFolder, id & ".par")
1291: If Not File.Exists(filename) Then Throw New Exception("Missing successful native dependency " & id)
1292: Return filename
        Catch ex As Exception
1294: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Sub ClearInitialRelations(ByVal occurrence As Object)
        Try
        ' Newly inserted occurrence has no user relations; remove automatic ground.
        For i As Integer = occurrence.Relations3d.Count To 1 Step -1
1302: occurrence.Relations3d.Item(i).Delete()
        Next
        Catch ex As Exception
1305: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Function SafeError(ByVal ex As Exception) As String
        While ex.InnerException IsNot Nothing
            ex = ex.InnerException
        End While
1313: Dim message As String = ex.Message
        message = System.Text.RegularExpressions.Regex.Replace(message, "(?i)[A-Z]:\\[^\r\n""<>|]*|\\\\[^\r\n""<>|]+", "<path>")
        message = System.Text.RegularExpressions.Regex.Replace(message, "/(?:[^\s/]+/)+[^\s]*", "<path>")
        For Each value As String In New String() {Environment.UserName, Environment.MachineName}
1317: If value.Length > 0 Then message = System.Text.RegularExpressions.Regex.Replace(message, "(?i)\b" & System.Text.RegularExpressions.Regex.Escape(value) & "\b", "<private>")
        Next
1319: Return message
    End Function

    Private Sub BlankProperties(ByVal doc As Object)
1323: Dim sets As Object = doc.Properties
1324: Dim summary As Object = doc.SummaryInfo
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
1339: If prop Is Nothing Then Continue For
                Try
1341: Dim key As String = CStr(prop.Name).Replace(" ", "").Replace("-", "").ToLowerInvariant()
1342: If New List(Of String)(New String() {"author", "company", "lastauthor", "lastsavedby", "manager", "username", "hardware"}).Contains(key) Then prop.Value = ""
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
1354: Dim low() As Double = {Double.PositiveInfinity, Double.PositiveInfinity, Double.PositiveInfinity}
1355: Dim high() As Double = {Double.NegativeInfinity, Double.NegativeInfinity, Double.NegativeInfinity}
1356: Dim volume As Double = 0, bodies As Integer = 0, faces As Integer = 0, edges As Integer = 0
1357: Dim vertices As New SortedSet(Of String)()
1358: Dim readable As New List(Of Object)()
        For i As Integer = 1 To CInt(doc.Models.Count)
            Try
1361: Dim candidate As Object = doc.Models.Item(i).Body
1362: Dim probe(2), probe2(2) As Double
1363: candidate.GetExactRange(probe, probe2)
                readable.Add(candidate)
            Catch readFailure As System.Runtime.InteropServices.COMException
                LogMessage("model " & CStr(i) & " has no readable body; skipped in the measurement")
            End Try
        Next
        For Each body As Object In readable
1370: Dim a(2), b(2) As Double
            body.GetExactRange(a, b)
            ' Measured on z87: with several bodies the exact physical-properties call reports the whole part for each body,
            ' so each body is read with its own Body.Volume (exact for planar and cylindrical solids) instead.
            volume += If(readable.Count > 1, CDbl(body.Volume), ExactVolume(body)) * 1000000000.0
            bodies += 1
            faces += CInt(body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll")).Count)
            edges += CInt(body.Edges(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll")).Count)
            For j As Integer=1 To CInt(body.Vertices.Count)
1379: Dim point(2) As Double
                body.Vertices.Item(j).GetPointData(point)
                vertices.Add(String.Join(",",Array.ConvertAll(point,Function(v) Math.Round(v*1000,6).ToString("F6",Globalization.CultureInfo.InvariantCulture))))
            Next
            For k As Integer = 0 To 2
                low(k) = Math.Min(low(k), a(k) * 1000.0)
                high(k) = Math.Max(high(k), b(k) * 1000.0)
            Next
        Next
1388: If bodies = 0 OrElse Double.IsNaN(volume) OrElse Double.IsInfinity(volume) OrElse volume <= 0 Then Throw New Exception("Invalid measured solid volume")
        For k As Integer = 0 To 2
1390: If Double.IsNaN(low(k)) OrElse Double.IsInfinity(low(k)) OrElse Double.IsNaN(high(k)) OrElse Double.IsInfinity(high(k)) OrElse low(k) > high(k) Then Throw New Exception("Invalid measured bounds")
        Next
1392: Dim fingerprint As String
        Using hash As System.Security.Cryptography.SHA256=System.Security.Cryptography.SHA256.Create()
            fingerprint=Convert.ToBase64String(hash.ComputeHash(System.Text.Encoding.UTF8.GetBytes(String.Join(";",vertices))))
        End Using
1396: Return New Dictionary(Of String, Object) From {{"vertex_fingerprint",fingerprint},{"volume", volume}, {"bbox", New Object() {low, high}}, {"size", New Double() {high(0)-low(0), high(1)-low(1), high(2)-low(2)}}, {"bodies", bodies}, {"faces", faces}, {"edges", edges}}
    End Function
    Private acceptedMeasurements As New Dictionary(Of String,Dictionary(Of String,Object))()
    Private Sub MeasureSheet(ByVal doc As Object, ByVal measured As Dictionary(Of String,Object))
1400: Dim settings As New Dictionary(Of String,Object)()
        For Each entry As String() In New String()(){New String(){"thickness","seSheetMetalGlobalMaterialThickness"},New String(){"bend_radius","seSheetMetalGlobalBendRadius"},New String(){"k_factor","seSheetMetalGlobalNeutralFactor"}}
1402: Dim value As Object=Nothing
            doc.GetGlobalParameter(ApiConstant("SheetMetalGlobalConstants",entry(1)),value)
            settings(entry(0))=CDbl(value)*If(entry(0)="k_factor",1,1000)
        Next
        measured("solidworks_sheet")=settings
1407: If CInt(doc.FlatPatternModels.Count)>0 Then
1408: Dim low(2),high(2) As Double
            doc.FlatPatternModels.Item(1).Body.GetExactRange(low,high)
1410: Dim sizes() As Double={(high(0)-low(0))*1000,(high(1)-low(1))*1000,(high(2)-low(2))*1000}
            Array.Sort(sizes)
            measured("flat")=New Double(){sizes(2),sizes(1)}
        End If
    End Sub
    Private Sub CompareTwin(ByVal id As String, ByVal measured As Dictionary(Of String,Object), ByVal expected As Object, ByVal misses As List(Of String))
1416: Dim baseId As String=Nothing
1417: If expected.ContainsKey("differs_from") Then baseId=id.Substring(0,id.Length-1) & CStr(expected("differs_from"))
1418: If expected.ContainsKey("manual") AndAlso (id="P05d" OrElse id="P05f") Then baseId=If(id="P05d","P05c","P05e")
1419: If baseId Is Nothing Then Return
1420: If Not acceptedMeasurements.ContainsKey(baseId) Then
            misses.Add("differs_from: measured missing successful " & baseId & ", expected own base measurement")
            Return
        End If
1424: Dim previous As Dictionary(Of String,Object)=acceptedMeasurements(baseId)
1425: Dim same As Boolean=CDbl(previous("faces"))=CDbl(measured("faces")) AndAlso Math.Abs(CDbl(previous("volume"))-CDbl(measured("volume")))<=Math.Abs(CDbl(previous("volume")))*VolumeTolerance
        For i As Integer=0 To 1
            For k As Integer=0 To 2
1428: If Math.Abs(CDbl(previous("bbox")(i)(k))-CDbl(measured("bbox")(i)(k)))>LengthTolerance Then same=False
            Next
        Next
1431: If CStr(previous("vertex_fingerprint"))<>CStr(measured("vertex_fingerprint")) Then same=False
1432: If same Then misses.Add("differs_from " & baseId & ": measured identical volume=" & measured("volume") & ", faces=" & measured("faces") & " and bounds/vertices; expected changed geometry")
    End Sub

    Private Sub CompareNumber(ByVal misses As List(Of String), ByVal label As String, ByVal actual As Object, ByVal expected As Object, ByVal tolerance As Double)
1436: If expected Is Nothing Then Return
1437: Dim a As Double = CDbl(actual), b As Double = CDbl(expected)
1438: If Double.IsNaN(a) OrElse Double.IsInfinity(a) OrElse Math.Abs(a-b) > tolerance Then misses.Add(label & ": measured " & a.ToString("R", Globalization.CultureInfo.InvariantCulture) & ", expected " & b.ToString("R", Globalization.CultureInfo.InvariantCulture))
    End Sub
    Private Function ImportTemplate(ByVal pattern As String) As String
        ' STEP import needs a template; any installed metric template of the right kind works, ANSI Metric preferred.
1442: Dim root As String = Path.Combine(Path.GetDirectoryName(programFolder), "Template")
1443: If Not Directory.Exists(root) Then Return Nothing
1444: Dim found As New List(Of String)(Directory.GetFiles(root, pattern, SearchOption.AllDirectories))
        found.Sort(StringComparer.OrdinalIgnoreCase)
        For Each candidate As String In found
1447: If candidate.IndexOf("ANSI Metric", StringComparison.OrdinalIgnoreCase) >= 0 Then Return candidate
        Next
1449: Return If(found.Count > 0, found(0), Nothing)
    End Function
    Private Sub Readback(ByVal app As Object, ByVal id As String, ByVal nativeSuffix As String, ByVal row As Dictionary(Of String, Object))
        ' Reopen what was just saved (native, then the STEP translated back in) and compare with the pre-save measurement.
1453: Dim measured As Dictionary(Of String, Object) = CType(row("measured"), Dictionary(Of String, Object))
1454: Dim report As New Dictionary(Of String, Object)()
        For Each suffix As String In New String() {nativeSuffix, ".step"}
1456: Dim doc As Object = Nothing
1457: Dim misses As New List(Of String)()
1458: Dim kind As String = If(suffix = ".step", "STEP", "native")
            Try
1460: stepName = "readback/open " & kind
1461: Dim target As String = Path.Combine(RunFolder, id & suffix)
1462: If suffix = ".step" Then
1463: Dim template As String = ImportTemplate(If(nativeSuffix = ".asm", "*metric assembly.asm", "*metric part.par"))
1464: If template Is Nothing Then
                        report(kind) = "skipped: no installed metric template for STEP import"
                        Continue For
                    End If
1468: doc = app.Documents.OpenWithTemplate(target, template, False)
                Else
1470: doc = app.Documents.Open(target)
                End If
1472: stepName = "readback/measure " & kind
1473: If nativeSuffix = ".asm" Then
                    ' A suppressed or excluded occurrence is not counted by the live session but is stored in the file, so a
                    ' reopened assembly may hold more occurrences, never fewer.
1476: If CInt(doc.Occurrences.Count) < CInt(measured("components")) Then misses.Add(id & " " & kind & " components: measured " & CStr(doc.Occurrences.Count) & ", expected at least " & CStr(measured("components")))
1477: If suffix <> ".step" Then CompareNumber(misses, id & " native relationships", doc.Relations3d.Count, measured("relationships"), 0)
                    report(kind) = New Dictionary(Of String, Object) From {{"components", CInt(doc.Occurrences.Count)}}
                Else
1480: Dim got As Dictionary(Of String, Object) = MeasurePart(doc)
1481: If suffix = ".step" AndAlso CInt(measured("bodies")) > 1 Then
                        ' Measured on z87: a STEP of two bodies comes back as one body (overlapping bodies joined into their union,
                        ' split bodies as the first one), so the STEP of a several-body part is only required to re-open as a
                        ' solid no bigger than the part; the native file carries the full comparison.
1485: If CDbl(got("volume")) <= 0 OrElse CDbl(got("volume")) > CDbl(measured("volume")) * 1.0001 Then misses.Add(id & " STEP volume: measured " & CStr(got("volume")) & ", expected a solid of at most " & CStr(measured("volume")))
                        report(kind) = New Dictionary(Of String, Object) From {{"volume", got("volume")}, {"bbox", got("bbox")}, {"faces", got("faces")}, {"note", "several-body part: the STEP re-enters as one body, so only a size bound is checked"}}
                        Continue For
                    End If
                    CompareNumber(misses, id & " " & kind & " volume", got("volume"), measured("volume"), Math.Abs(CDbl(measured("volume"))) * 0.0001)
1490: Dim lowGot As Double() = DirectCast(DirectCast(got("bbox"), Object())(0), Double()), highGot As Double() = DirectCast(DirectCast(got("bbox"), Object())(1), Double())
1491: Dim lowWant As Double() = DirectCast(DirectCast(measured("bbox"), Object())(0), Double()), highWant As Double() = DirectCast(DirectCast(measured("bbox"), Object())(1), Double())
                    For k As Integer = 0 To 2
                        CompareNumber(misses, id & " " & kind & " bbox low[" & CStr(k) & "]", lowGot(k), lowWant(k), 0.01)
                        CompareNumber(misses, id & " " & kind & " bbox high[" & CStr(k) & "]", highGot(k), highWant(k), 0.01)
                    Next
1496: If suffix <> ".step" Then CompareNumber(misses, id & " native faces", got("faces"), measured("faces"), 0)
                    report(kind) = New Dictionary(Of String, Object) From {{"volume", got("volume")}, {"bbox", got("bbox")}, {"faces", got("faces")}}
                End If
            Finally
1500: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
            End Try
1502: If misses.Count > 0 Then Throw New Exception("saved " & kind & " readback differs: " & String.Join("; ", misses.ToArray()))
        Next
        row("readback") = report
    End Sub
    Private Function CompareExpected(ByVal measured As Dictionary(Of String, Object), ByVal expected As Object) As List(Of String)
1507: Dim misses As New List(Of String)()
1508: If expected.ContainsKey("volume") AndAlso expected("volume") IsNot Nothing Then CompareNumber(misses, "volume", measured("volume"), expected("volume"), Math.Abs(CDbl(expected("volume"))) * VolumeTolerance)
1509: If expected.ContainsKey("bbox") AndAlso expected("bbox") IsNot Nothing Then
            For i As Integer = 0 To 1
                For k As Integer = 0 To 2
                    CompareNumber(misses, "bbox[" & i & "][" & k & "]", measured("bbox")(i)(k), expected("bbox")(i)(k), LengthTolerance)
                Next
            Next
        End If
1516: If expected.ContainsKey("size") AndAlso expected("size") IsNot Nothing Then
            For k As Integer = 0 To 2
                CompareNumber(misses, "size[" & k & "]", measured("size")(k), expected("size")(k), LengthTolerance)
            Next
        End If
        For Each key As String In New String() {"bodies", "faces", "edges"}
1522: If expected.ContainsKey(key) Then CompareNumber(misses, key, measured(key), expected(key), 0)
        Next
1524: If expected.ContainsKey("solidworks_sheet") Then
1525: If Not measured.ContainsKey("solidworks_sheet") Then
                misses.Add("sheet settings: measured missing, expected native sheet settings")
            Else
                For Each key As String In New String(){"thickness","bend_radius","k_factor"}
1529: If expected("solidworks_sheet").ContainsKey(key) Then CompareNumber(misses,"sheet." & key,measured("solidworks_sheet")(key),expected("solidworks_sheet")(key),If(key="k_factor",0.00000001,LengthTolerance))
                Next
            End If
        End If
1533: If expected.ContainsKey("flat") AndAlso expected("flat") IsNot Nothing Then
1534: If Not measured.ContainsKey("flat") Then
                misses.Add("flat: measured missing, expected flat dimensions")
            Else
                For k As Integer=0 To 1
                    CompareNumber(misses,"flat[" & k & "]",measured("flat")(k),expected("flat")(k),LengthTolerance)
                Next
            End If
        End If
1542: Return misses
    End Function

    ' ---- Drawings (Draft documents). Everything below is read by the emitter from solidedge_draft.vb. Lengths are metres in the API.
    Private draftDims As New List(Of Object)()

    Private Function DNum(ByVal v As Object) As Double
1549: Return Convert.ToDouble(v, Globalization.CultureInfo.InvariantCulture)
    End Function
    Private Function DDict(ByVal v As Object) As Dictionary(Of String, Object)
1552: Return CType(v, Dictionary(Of String, Object))
    End Function
    Private Function DList(ByVal v As Object) As Object()
1555: If v Is Nothing Then Return New Object() {}
1556: Return CType(v, Object())
    End Function
    Private Function DHas(ByVal d As Dictionary(Of String, Object), ByVal key As String) As Boolean
1559: Return d.ContainsKey(key) AndAlso d(key) IsNot Nothing
    End Function
    Private Function DScale(ByVal text As Object) As Double
1562: If text Is Nothing Then Return 1.0
1563: Dim p As String() = CStr(text).Split(":"c)
1564: Return DNum(p(0)) / DNum(p(1))
    End Function
    Private Function DSheetCode(ByVal size As String, ByVal orientation As String) As Integer
1567: Dim tall As Boolean = orientation.StartsWith("portrait")
1568: If size = "A4" Then Return If(tall, 28, 29)
1569: If size = "A3" Then Return If(tall, 30, 31)
1570: If size = "Letter" Then Return If(tall, 12, 13)
1571: Throw New Exception("Sheet size " & size & " is not mapped")
    End Function
    Private Function DTemplate() As String
1574: Dim p As String = Path.Combine(Path.GetDirectoryName(programFolder), "Template", "ISO Metric", "iso metric draft.dft")
1575: If Not File.Exists(p) Then Throw New Exception("The installed Solid Edge has no ISO Metric draft template")
1576: Return p
    End Function
    Private Sub DBuildPart(ByVal app As Object, ByVal partId As String)
1579: Dim target As String = Path.Combine(RunFolder, partId & ".par")
1580: If File.Exists(target) Then Return
1581: Dim doc As Object = Nothing
        Try
1583: stepName = "draft model " & partId
            currentRecipe = partId
1585: doc = app.Documents.Add("SolidEdge.PartDocument")
1586: doc.ModelingMode = 2
            InitializeInterop(app)
1588: BuildDesign(doc, partId)
1589: BlankProperties(doc)
1590: doc.SaveAs(target)
        Finally
            currentRecipe = ""
1593: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
        End Try
    End Sub
    Private Sub DBuildModel(ByVal app As Object, ByVal model As Dictionary(Of String, Object))
        For Each part As Object In DList(model("parts"))
            DBuildPart(app, CStr(DDict(part)("id")))
        Next
1600: If CStr(model("kind")) <> "assembly" Then Return
1601: Dim target As String = Path.Combine(RunFolder, CStr(model("file")))
1602: If File.Exists(target) Then Return
1603: Dim doc As Object = Nothing
        Try
1605: stepName = "draft assembly " & CStr(model("name"))
1606: doc = app.Documents.Add("SolidEdge.AssemblyDocument")
1607: BlankProperties(doc)
1608: doc.SaveAs(target)
            For Each c As Object In DList(model("components"))
1610: Dim comp As Dictionary(Of String, Object) = DDict(c)
1611: Dim occ As Object = doc.Occurrences.AddByFilename(Dependency(Path.GetFileNameWithoutExtension(CStr(comp("file")))))
                ClearInitialRelations(occ)
1613: Dim at As Object() = DList(comp("at"))
                occ.PutTransform(DNum(at(0)) / 1000, DNum(at(1)) / 1000, DNum(at(2)) / 1000, 0, 0, 0)
1615: If CBool(comp("grounded")) Then doc.Relations3d.AddGround(occ)
            Next
1617: BlankProperties(doc)
1618: doc.SaveAs(target)
        Finally
1620: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
        End Try
    End Sub
    Private Function DLines(ByVal view As Object) As List(Of Double())
        ' straight edges of a view: x1,y1,x2,y2 in metres in the view's own sheet frame
1625: Dim result As New List(Of Double())()
1626: Dim lines As Object = view.DVLines2d
        For i As Integer = 1 To CInt(lines.Count)
1628: Dim x1, y1, x2, y2 As Double
            lines.Item(i).GetStartPoint(x1, y1)
            lines.Item(i).GetEndPoint(x2, y2)
            result.Add(New Double() {x1, y1, x2, y2})
        Next
1633: Return result
    End Function
    Private Function DLineIndex(ByVal view As Object, ByVal horizontal As Boolean, ByVal length As Double, ByVal pick As String) As Integer
        ' index (1 based) of the horizontal or vertical edge of the wanted length; pick = min/max of the cross coordinate
1637: Dim best As Integer = 0, bestCross As Double = 0
1638: Dim all As List(Of Double()) = DLines(view)
        For i As Integer = 0 To all.Count - 1
1640: Dim l As Double() = all(i)
1641: Dim len As Double = Math.Sqrt((l(2) - l(0)) ^ 2 + (l(3) - l(1)) ^ 2)
1642: Dim isH As Boolean = Math.Abs(l(3) - l(1)) < 0.0000001
1643: Dim isV As Boolean = Math.Abs(l(2) - l(0)) < 0.0000001
1644: If Math.Abs(len - length) > 0.00001 Then Continue For
1645: If horizontal AndAlso Not isH Then Continue For
1646: If Not horizontal AndAlso Not isV Then Continue For
1647: Dim cross As Double = If(horizontal, l(1), l(0))
1648: If best = 0 OrElse (pick = "min" AndAlso cross < bestCross) OrElse (pick = "max" AndAlso cross > bestCross) Then
                best = i + 1
                bestCross = cross
            End If
        Next
1653: If best = 0 Then Throw New Exception("no " & If(horizontal, "horizontal", "vertical") & " edge of length " & CStr(Math.Round(length * 1000, 3)) & " mm in the view")
1654: Return best
    End Function
    Private Function DDump(ByVal view As Object) As String
1657: Dim parts As New List(Of String)()
        For Each l As Double() In DLines(view)
            parts.Add("(" & CStr(Math.Round(l(0) * 1000, 2)) & "," & CStr(Math.Round(l(1) * 1000, 2)) & ")-(" & CStr(Math.Round(l(2) * 1000, 2)) & "," & CStr(Math.Round(l(3) * 1000, 2)) & ")")
        Next
1661: Dim circles As Object = view.DVCircles2d
        For i As Integer = 1 To CInt(circles.Count)
1663: Dim cx, cy As Double
            circles.Item(i).GetCenterPoint(cx, cy)
            parts.Add("circle@" & CStr(Math.Round(cx * 1000, 2)) & "," & CStr(Math.Round(cy * 1000, 2)))
        Next
1667: Return String.Join(" ", parts.ToArray())
    End Function
    Private Function DDimValue(ByVal d As Object) As Double
1670: Return CDbl(d.Value)
    End Function
    Private Function DMakeDimension(ByVal sh As Object, ByVal views As List(Of Object), ByVal spec As Dictionary(Of String, Object), ByVal model As String) As Dictionary(Of String, Object)
1673: Dim kind As String = CStr(spec("type"))
1674: stepName = "dimension " & kind & If(DHas(spec, "across"), " across the hole", If(DHas(spec, "between"), " between points", ""))
1675: Dim want As Double = If(DHas(spec, "value"), DNum(spec("value")), 0.0)
1676: Dim view As Object = views(0)
1677: Dim d As Object = Nothing
1678: Dim record As New Dictionary(Of String, Object) From {{"type", kind}, {"want", want}}
1679: If DHas(spec, "view") AndAlso views.Count > 1 Then view = views(views.Count - 1)
1680: If DHas(spec, "across") Then
            ' distance between the two wall edges of the hole in the section view
1682: Dim verticals As New List(Of Integer)()
1683: Dim all As List(Of Double()) = DLines(view)
            For i As Integer = 0 To all.Count - 1
1685: If Math.Abs(all(i)(2) - all(i)(0)) < 0.0000001 AndAlso Math.Abs(Math.Abs(all(i)(3) - all(i)(1)) - 0.01) < 0.00001 AndAlso Math.Abs(all(i)(0)) < want / 1000 * 0.51 Then verticals.Add(i + 1)
            Next
1687: If verticals.Count < 2 Then Throw New Exception("the section view shows " & CStr(verticals.Count) & " hole wall edges, expected 2")
1688: Dim a As Object = view.DVLines2d.Item(verticals(0)), b As Object = view.DVLines2d.Item(verticals(1))
1689: Dim xa, ya, xb, yb, xe, ye As Double
            a.GetStartPoint(xa, ya)
            a.GetEndPoint(xe, ye)
            ya = (ya + ye) / 2
            b.GetStartPoint(xb, yb)
            b.GetEndPoint(xe, ye)
            yb = (yb + ye) / 2
            d = sh.Dimensions.AddDistanceBetweenObjects(a, xa, ya, 0, False, b, xb, yb, 0, False)
        ElseIf kind = "radius" Then
            For Each candidate As Object In views
1699: If CInt(candidate.DVCircles2d.Count) > 0 Then view = candidate
            Next
1701: Dim circles As Object = view.DVCircles2d
1702: If CInt(circles.Count) < 1 Then Throw New Exception("the view shows no circle for a radius dimension")
            d = sh.Dimensions.AddRadius(circles.Item(1))
        ElseIf kind = "angle" Then
1705: Dim all As List(Of Double()) = DLines(view)
1706: Dim topIdx As Integer = 0, slopeIdx As Integer = 0
            For i As Integer = 0 To all.Count - 1
1708: Dim l As Double() = all(i)
1709: If Math.Abs(l(3) - l(1)) < 0.0000001 AndAlso (topIdx = 0 OrElse l(1) > all(topIdx - 1)(1)) Then topIdx = i + 1
1710: If Math.Abs(l(3) - l(1)) > 0.0000001 AndAlso Math.Abs(l(2) - l(0)) > 0.0000001 Then slopeIdx = i + 1
            Next
1712: If topIdx = 0 OrElse slopeIdx = 0 Then Throw New Exception("the view has no sloped edge or top edge for an angle")
1713: Dim t As Object = view.DVLines2d.Item(topIdx), s As Object = view.DVLines2d.Item(slopeIdx)
1714: Dim tx, ty, sx, sy As Double
            t.GetStartPoint(tx, ty)
            s.GetEndPoint(sx, sy)
            d = sh.Dimensions.AddAngleBetweenObjects(t, tx, ty, 0, False, s, sx, sy, 0, False)
        ElseIf kind = "aligned" Then
1719: Dim all As List(Of Double()) = DLines(view)
1720: Dim idx As Integer = 0
            For i As Integer = 0 To all.Count - 1
1722: Dim l As Double() = all(i)
1723: If Math.Abs(l(3) - l(1)) > 0.0000001 AndAlso Math.Abs(l(2) - l(0)) > 0.0000001 Then idx = i + 1
            Next
1725: If idx = 0 Then Throw New Exception("the view shows no sloped edge")
            d = sh.Dimensions.AddLength(view.DVLines2d.Item(idx))
        ElseIf DHas(spec, "between") Then
1728: Dim p As Object() = DList(spec("between"))
1729: Dim p0 As Object() = DList(p(0)), p1 As Object() = DList(p(1))
1730: Dim dx As Double = Math.Abs(DNum(p1(0)) - DNum(p0(0))), dy As Double = Math.Abs(DNum(p1(1)) - DNum(p0(1))), dz As Double = Math.Abs(DNum(p1(2)) - DNum(p0(2)))
1731: If model = "D04a" AndAlso Math.Abs(DNum(p0(1)) - 15) < 0.001 AndAlso Math.Abs(DNum(p1(1)) - 15) < 0.001 Then
                For Each candidate As Object In views
1733: If CInt(candidate.DVCircles2d.Count) > 0 Then view = candidate
                Next
                ' hole centre from the back face (x = 0): in the top view, the left edge to the circle centre
1736: Dim circles As Object = view.DVCircles2d
1737: If CInt(circles.Count) < 1 Then Throw New Exception("the view shows no hole circle")
1738: Dim cx, cy As Double
                circles.Item(1).GetCenterPoint(cx, cy)
1740: Dim all As List(Of Double()) = DLines(view)
1741: Dim li As Integer = 0
                For i As Integer = 0 To all.Count - 1
1743: If Math.Abs(all(i)(2) - all(i)(0)) < 0.0000001 AndAlso (li = 0 OrElse all(i)(0) < all(li - 1)(0)) Then li = i + 1
                Next
1745: Dim le As Object = view.DVLines2d.Item(li)
1746: Dim lx, ly As Double
                le.GetStartPoint(lx, ly)
                d = sh.Dimensions.AddDistanceBetweenObjects(le, lx, cy, 0, False, circles.Item(1), cx, cy, 0, True)
            Else
                ' an edge of the model: pick the horizontal / vertical edge of that length, in the view that shows it
1751: Dim horizontal As Boolean = (dx > dz)
1752: Dim length As Double = Math.Max(dx, dz) / 1000
1753: Dim pickView As Object = view
1754: Dim index As Integer = 0
                For Each candidate As Object In views
                    Try
                        index = DLineIndex(candidate, horizontal, length, If(horizontal, "min", If(dz > 0 AndAlso Math.Abs(DNum(p0(0))) < 0.001, "min", "max")))
                        pickView = candidate
                        Exit For
                    Catch
                    End Try
                Next
1763: If index = 0 Then Throw New Exception("no view shows an edge of " & CStr(Math.Max(dx, dz)) & " mm")
                d = sh.Dimensions.AddLength(pickView.DVLines2d.Item(index))
            End If
        Else
            ' linear: width (horizontal) or height (vertical) of the view; without an axis, the bottom horizontal edge of that length
1768: Dim horizontal As Boolean = (Not DHas(spec, "axis")) OrElse (CStr(spec("axis")) = "width")
1769: Dim index As Integer = DLineIndex(view, horizontal, want / 1000, "min")
            d = sh.Dimensions.AddLength(view.DVLines2d.Item(index))
        End If
1772: Dim got As Double = DDimValue(d)
1773: If kind = "angle" Then
            record("got") = got * 180.0 / Math.PI
            record("unit") = "deg"
        Else
            record("got") = got * 1000
            record("unit") = "mm"
        End If
1780: Dim wantCmp As Double = want
1781: If kind = "angle" Then
            ' between the top edge and the sloped edge of the plate: 135 degrees inside the part (45 as the supplement)
1783: Dim g As Double = CDbl(record("got"))
            record("want") = 135.0
1785: If Math.Abs(g - 135.0) > 0.05 AndAlso Math.Abs(g - 45.0) > 0.05 Then Throw New Exception("angle dimension reads " & CStr(Math.Round(g, 4)) & " degrees, expected 135 (or 45)")
        Else
1787: If Math.Abs(CDbl(record("got")) - want) > 0.01 Then Throw New Exception(kind & " dimension reads " & CStr(Math.Round(CDbl(record("got")), 4)) & " mm, expected " & CStr(want) & "; view edges " & DDump(view))
        End If
1789: Return record
    End Function

    Private Sub DDraftRun(ByVal app As Object, ByVal id As String, ByVal data As Dictionary(Of String, Object), ByVal row As Dictionary(Of String, Object))
1793: Dim notes As New List(Of String)()
1794: Dim models As New Dictionary(Of String, Dictionary(Of String, Object))()
        For Each m As Object In DList(data("models"))
1796: Dim md As Dictionary(Of String, Object) = DDict(m)
            models(CStr(md("name"))) = md
            DBuildModel(app, md)
        Next
1800: Dim dft As Object = Nothing
1801: Dim sheetsData As Object() = DList(data("sheets"))
1802: Dim dftPath As String = Path.Combine(RunFolder, id & ".dft")
1803: Dim pdfPath As String = Path.Combine(RunFolder, id & ".pdf")
1804: Dim files As New List(Of String)()
1805: Dim dimRecords As New List(Of Object)()
1806: Dim viewCounts As New List(Of Object)()
1807: Dim extentBefore As String = ""
        Try
1809: stepName = "Documents.Add draft"
            dft = app.Documents.Add("SolidEdge.DraftDocument", DTemplate())
1811: Dim links As New Dictionary(Of String, Object)()
1812: Dim projection As String = ""
            Try
1814: Dim pv As Integer = CInt(dft.FilePreferences.DVProjectionAngle)
                projection = Convert.ToString([Enum].GetName(ApiType("DrawingViewProjectionAngleConstants"), pv)) & "=" & CStr(pv)
            Catch ex As Exception
                projection = "unknown"
            End Try
            notes.Add("projection angle " & projection)
1820: Dim firstAngle As Boolean = projection.ToLowerInvariant().Contains("first")
1821: Dim number As Integer = 0
            For Each s As Object In sheetsData
                number += 1
1824: Dim sd As Dictionary(Of String, Object) = DDict(s)
1825: stepName = "sheet " & CStr(number)
1826: Dim sh As Object
1827: If number = 1 Then
                    sh = dft.ActiveSheet
                Else
                    sh = dft.Sheets.Add("Sheet" & CStr(number), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value)
                    sh.Activate()
                End If
                sh.SheetSetup.SheetSizeOption = DSheetCode(CStr(sd("size")), CStr(sd("orientation")))
1834: Dim w As Double = CDbl(sh.SheetSetup.SheetWidth), h As Double = CDbl(sh.SheetSetup.SheetHeight)
1835: Dim modelName As String = CStr(sd("model"))
1836: Dim model As Dictionary(Of String, Object) = models(modelName)
1837: Dim modelPath As String = Path.Combine(RunFolder, CStr(model("file")))
1838: If Not links.ContainsKey(modelPath) Then links(modelPath) = dft.ModelLinks.Add(modelPath)
1839: Dim ml As Object = links(modelPath)
1840: Dim isAssembly As Boolean = (CStr(model("kind")) = "assembly")
1841: Dim viewObjs As New List(Of Object)()
1842: Dim baseView As Object = Nothing
1843: Dim baseScale As Double = 1.0
1844: Dim bw As Double = 0, bh As Double = 0
1845: Dim bx As Double = 0, by As Double = h * 0.5
                For Each vv As Object In DList(sd("views"))
1847: Dim v As Dictionary(Of String, Object) = DDict(vv)
1848: Dim t As String = CStr(v("type"))
1849: stepName = "sheet " & CStr(number) & " view " & t
1850: Dim scale As Double = If(DHas(v, "scale"), DScale(v("scale")), baseScale)
1851: Dim dv As Object = Nothing
1852: If t = "base" Then
1853: Dim orient As Integer = 4
1854: If DHas(v, "orientation") Then
1855: Dim o As String = CStr(v("orientation"))
1856: If o = "Top" Then orient = 1
1857: If o = "Front" Then orient = 4
                        ElseIf modelName = "D06a" Then
                            orient = 1
                        End If
                        bx = 0.05 + 0.04
1862: If baseView Is Nothing AndAlso viewObjs.Count = 0 Then
                            bx = If(w > 0.25, w * 0.30, w * 0.38)
                        End If
1865: If isAssembly Then
                            dv = sh.DrawingViews.AddAssemblyView(ml, orient, scale, bx, by, 0, "", False, 0)
                        Else
                            dv = sh.DrawingViews.AddPartView(ml, orient, scale, bx, by, 0)
                        End If
1870: If baseView Is Nothing Then
                            baseView = dv
                            baseScale = scale
                        End If
1874: Dim x0, y0, x1, y1 As Double
                        dv.Range(x0, y0, x1, y1)
                        bw = x1 - x0
                        bh = y1 - y0
                    ElseIf t = "projected" Then
1879: If baseView Is Nothing Then Throw New Exception("a projected view needs a base view")
1880: Dim ratio As Double = scale / baseScale
1881: Dim fold As Integer
1882: Dim px As Double, py As Double
1883: Dim dir As String = If(DHas(v, "direction"), CStr(v("direction")), If(CStr(v("orientation")) = "Top", "vertical", If(CStr(v("orientation")) = "Right", "beside", "iso")))
1884: If dir = "iso" Then
                            dv = sh.DrawingViews.AddPartView(ml, 9, scale, w * 0.75, h * 0.62, 0)
                        Else
1887: Dim wantTop As Boolean = (dir = "vertical")
1888: If wantTop Then
                                fold = If(firstAngle AndAlso DHas(v, "orientation"), 2, 1)
                                px = bx
                                py = by + If(fold = 1, 1, -1) * (bh / 2 + Math.Max(bw, bh) * ratio / 2 + 0.02)
                            Else
                                fold = If(firstAngle AndAlso DHas(v, "orientation"), 4, 3)
                                px = bx + If(fold = 3, 1, -1) * (bw / 2 + Math.Max(bw, bh) * ratio / 2 + 0.02)
                                py = by
                            End If
                            dv = sh.DrawingViews.AddByFold(baseView, fold, px, py)
1898: If Math.Abs(ratio - 1.0) > 0.000001 Then
                                dv.ScaleFactor = scale
                            End If
                        End If
                    ElseIf t = "section" Then
1903: Dim cp As Object = baseView.CuttingPlanes.Add()
1904: Dim bx0, by0 As Double
                        baseView.GetOrigin(bx0, by0)
1906: Dim lx As Double = bx0 + DNum(DDict(v("line"))("x")) / 1000 * baseScale
                        cp.Profile.Lines2d.AddBy2Points(lx, by0 - bh / 2 - 0.01, lx, by0 + bh / 2 + 0.01)
                        cp.Caption = "A"
                        dv = cp.CreateView(0)
                        dv.SetOrigin(bx0 + bw / 2 + 0.04 + bw / 2, by0)
                    ElseIf t = "detail" Then
1912: Dim bx0, by0 As Double
                        baseView.GetOrigin(bx0, by0)
1914: Dim radius As Double = DNum(v("diameter")) / 2000 * baseScale
1915: Dim cx As Double = bx0 + bw / 2, cy As Double = by0 + bh / 2
                        dv = sh.DrawingViews.AddDetailView(baseView, cx, cy, radius, scale, bx0 + bw / 2 + 0.05, by0 + bh / 2 + 0.03, False)
                    Else
1918: Throw New Exception("view type " & t)
                    End If
                    viewObjs.Add(dv)
1921: If DHas(v, "labels") AndAlso CBool(v("labels")) Then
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
1936: stepName = "sheet " & CStr(number) & " dimension"
1937: Dim spec As Dictionary(Of String, Object) = DDict(dd)
1938: Dim target As New List(Of Object)()
1939: If DHas(spec, "view") AndAlso viewObjs.Count > 1 Then target.Add(viewObjs(0))
                    target.Add(viewObjs(If(DHas(spec, "view") AndAlso viewObjs.Count > 1, viewObjs.Count - 1, 0)))
1941: If Not DHas(spec, "view") Then
                        target.Clear()
                        For Each vo As Object In viewObjs
                            target.Add(vo)
                        Next
                    End If
                    dimRecords.Add(DMakeDimension(sh, target, spec, modelName))
                Next
1949: If DHas(sd, "note") Then
1950: stepName = "sheet " & CStr(number) & " note"
1951: Dim note As Dictionary(Of String, Object) = DDict(sd("note"))
1952: Dim x0, y0, x1, y1 As Double
                    baseView.Range(x0, y0, x1, y1)
1954: Dim topIdx As Integer = 0
1955: Dim allLines As List(Of Double()) = DLines(baseView)
                    For i As Integer = 0 To allLines.Count - 1
1957: If Math.Abs(allLines(i)(3) - allLines(i)(1)) < 0.0000001 AndAlso (topIdx = 0 OrElse allLines(i)(1) > allLines(topIdx - 1)(1)) Then topIdx = i + 1
                    Next
1959: If topIdx = 0 Then Throw New Exception("the base view has no horizontal top edge")
1960: Dim tl As Object = baseView.DVLines2d.Item(topIdx)
1961: Dim tx, ty As Double
                    tl.GetStartPoint(tx, ty)
                    ' a callout: text with a leader to the top edge (Leaders.Add leaves the document unsaveable on this machine)
1964: Dim balloonTypes As Type = ApiType("DimBalloonTypeConstants")
1965: Dim calloutType As Object = Nothing
                    For Each nm As String In [Enum].GetNames(balloonTypes)
1967: If nm.ToLowerInvariant().Contains("callout") AndAlso calloutType Is Nothing Then calloutType = [Enum].Parse(balloonTypes, nm)
                    Next
                    notes.Add("balloon types: " & String.Join(" ", [Enum].GetNames(balloonTypes)))
1970: If calloutType Is Nothing Then Throw New Exception("no callout balloon type")
1971: Dim bal As Object = sh.Balloons.AddByTerminator(tl, (x0 + x1) / 2, ty, 0, False)
                    bal.BalloonType = CInt(calloutType)
                    bal.BalloonText = CStr(note("text"))
                    bal.SetFreeSpacePoint(x1 + 0.03, y1 + 0.02, 0)
                End If
1976: If DHas(sd, "parts_list") Then
1977: stepName = "sheet " & CStr(number) & " parts list"
1978: Dim pls As Object = Nothing
1979: Dim last As String = ""
                    For Each holder As Object In New Object() {dft, sh, baseView}
                        Try
                            pls = holder.PartsLists
1983: If pls IsNot Nothing Then Exit For
                        Catch ex As Exception
                            last = ex.Message
                        End Try
                    Next
1988: If pls Is Nothing Then Throw New Exception("no PartsLists collection on the draft document, sheet or view: " & last)
1989: Dim balloons As Integer = If(DList(sd("balloons")).Length > 0, 1, 0)
1990: Dim pl As Object = pls.Add(baseView, "", balloons, 1)
                    pl.SetOrigin(w - 0.12, h - 0.03)
                    pl.Update()
                End If
            Next
1995: If DHas(data, "edit") Then
1996: stepName = "edit the part and update the drawing"
1997: Dim edit As Dictionary(Of String, Object) = DDict(data("edit"))
1998: Dim v1 As Object = dft.Sheets.Item(1).DrawingViews.Item(1)
1999: Dim a0, b0, a1, b1 As Double
                v1.Range(a0, b0, a1, b1)
                extentBefore = CStr(Math.Round((a1 - a0) * 1000, 3)) & " x " & CStr(Math.Round((b1 - b0) * 1000, 3))
2002: Dim partFile As String = Path.Combine(RunFolder, CStr(DDict(DList(data("models"))(0))("file")))
2003: Dim partDoc As Object = app.Documents.Open(partFile)
                Try
2005: Dim ext As Object = partDoc.Models.Item(1).ExtrudedProtrusions.Item(1)
                    Try
                        ext.Depth = DNum(edit("distance")) / 1000
                    Catch ex As Exception
2009: Dim names As New List(Of String)()
                        For Each mi As System.Reflection.MemberInfo In ApiType("ExtrudedProtrusion").GetMembers()
2011: If System.Text.RegularExpressions.Regex.IsMatch(mi.Name, "Depth|Length|Distance|Extent|Dimension|Offset") Then names.Add(mi.Name)
                        Next
2013: Throw New Exception("ExtrudedProtrusion length not settable (" & ex.Message & "); members: " & String.Join(" ", names.ToArray()))
                    End Try
2015: BlankProperties(partDoc)
                    partDoc.Save()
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
2028: Dim extentAfter As String = CStr(Math.Round((a1 - a0) * 1000, 3)) & " x " & CStr(Math.Round((b1 - b0) * 1000, 3))
                notes.Add("view extent before the part edit " & extentBefore & " mm, after " & extentAfter & " mm")
2030: If extentBefore = extentAfter Then Throw New Exception("the drawing view did not change when its part was edited (" & extentBefore & " mm)")
            End If
            ' title block fields: the recipe's own values; author and company are the fixed builder identity
2033: stepName = "title block"
2034: BlankProperties(dft)
            dft.SummaryInfo.Author = "Fixture Builder"
            dft.SummaryInfo.Company = "Fixture Builder"
2037: Dim tb2 As Object = data("title_block")
2038: If TypeOf tb2 Is Dictionary(Of String, Object) Then
2039: Dim t2 As Dictionary(Of String, Object) = DDict(tb2)
2040: If DHas(t2, "title") Then dft.SummaryInfo.Title = CStr(t2("title"))
2041: If DHas(t2, "part_number") Then dft.SummaryInfo.DocumentNumber = CStr(t2("part_number"))
2042: If DHas(t2, "designer") Then dft.SummaryInfo.Manager = CStr(t2("designer"))
            End If
2044: stepName = "SaveAs draft"
            dft.SaveAs(dftPath)
            files.Add(id & ".dft")
2047: stepName = "SaveAs PDF"
            dft.SaveAs(pdfPath)
            files.Add(id & ".pdf")
2050: If DHas(data, "export") Then
2051: stepName = "export DXF"
                files.AddRange(DExportDxf(dft, id, sheetsData.Length))
            End If
        Finally
2055: If dft IsNot Nothing Then dft.Close(False, System.Reflection.Missing.Value, False)
        End Try
2057: stepName = "draft readback"
2058: Dim problems As List(Of String) = DReadback(app, id, dftPath, data, dimRecords, notes)
2059: Dim pdfInfo As New FileInfo(pdfPath)
2060: If Not pdfInfo.Exists OrElse pdfInfo.Length < 600 Then problems.Add("the exported PDF is empty")
        row("measured") = New Dictionary(Of String, Object) From {{"sheets", sheetsData.Length}, {"views", viewCounts.ToArray()}, {"dimensions", dimRecords.ToArray()}, {"pdf_bytes", pdfInfo.Length}}
        row("observations") = notes.ToArray()
2063: If problems.Count > 0 Then
            row("status") = "fail"
            row("mismatches") = problems
2066: Throw New Exception(String.Join("; ", problems.ToArray()))
        End If
        For Each m As Object In DList(data("models"))
2069: Dim md As Dictionary(Of String, Object) = DDict(m)
            For Each part As Object In DList(md("parts"))
                files.Add(CStr(DDict(part)("id")) & ".par")
            Next
2073: If CStr(md("kind")) = "assembly" Then files.Add(CStr(md("file")))
        Next
        row("files") = files.ToArray()
    End Sub
    Private Function DExportDxf(ByVal dft As Object, ByVal id As String, ByVal sheetCount As Integer) As List(Of String)
2078: Dim made As New List(Of String)()
2079: If sheetCount <= 1 Then
            dft.SaveCopyAs(Path.Combine(RunFolder, id & ".dxf"))
            made.Add(id & ".dxf")
        Else
2083: Dim folder As String = Path.Combine(RunFolder, id & "-dxf")
            Directory.CreateDirectory(folder)
            For n As Integer = 1 To sheetCount
                dft.Sheets.Item(n).Activate()
                dft.SaveCopyAs(Path.Combine(folder, id & "-sheet" & CStr(n) & ".dxf"))
            Next
2089: Dim asm As System.Reflection.Assembly = System.Reflection.Assembly.Load("System.IO.Compression.FileSystem, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b77a5c561934e089")
2090: Dim zipType As Type = asm.GetType("System.IO.Compression.ZipFile")
            zipType.GetMethod("CreateFromDirectory", New Type() {GetType(String), GetType(String)}).Invoke(Nothing, New Object() {folder, Path.Combine(RunFolder, id & ".zip")})
            made.Add(id & ".zip")
        End If
        For Each f As String In made
2095: If New FileInfo(Path.Combine(RunFolder, f)).Length = 0 Then Throw New Exception("export " & f & " is empty")
        Next
2097: Return made
    End Function
    Private Function DReadback(ByVal app As Object, ByVal id As String, ByVal path As String, ByVal data As Dictionary(Of String, Object), ByVal dimRecords As List(Of Object), ByVal notes As List(Of String)) As List(Of String)
2100: Dim problems As New List(Of String)()
2101: Dim doc As Object = Nothing
        Try
2103: doc = app.Documents.Open(path)
2104: Dim sheetsData As Object() = DList(data("sheets"))
2105: Dim sheetCount As Integer = CInt(doc.Sheets.Count)
2106: Dim workSheets As New List(Of Object)()
            For i As Integer = 1 To sheetCount
2108: Dim sh As Object = doc.Sheets.Item(i)
2109: If CInt(sh.SectionType) = 0 Then workSheets.Add(sh)
            Next
2111: If workSheets.Count <> sheetsData.Length Then problems.Add("sheets: read back " & CStr(workSheets.Count) & ", expected " & CStr(sheetsData.Length))
2112: Dim dimsTotal As Integer = 0
            For i As Integer = 0 To Math.Min(workSheets.Count, sheetsData.Length) - 1
2114: Dim sh As Object = workSheets(i)
2115: Dim sd As Dictionary(Of String, Object) = DDict(sheetsData(i))
2116: Dim expectViews As Integer = DList(sd("views")).Length
2117: Dim gotViews As Integer = CInt(sh.DrawingViews.Count)
2118: If gotViews <> expectViews Then problems.Add("sheet " & CStr(i + 1) & " views: read back " & CStr(gotViews) & ", expected " & CStr(expectViews))
2119: Dim code As Integer = DSheetCode(CStr(sd("size")), CStr(sd("orientation")))
2120: If CInt(sh.SheetSetup.SheetSizeOption) <> code Then problems.Add("sheet " & CStr(i + 1) & " size code: read back " & CStr(sh.SheetSetup.SheetSizeOption) & ", expected " & CStr(code))
2121: Dim types As New List(Of String)()
                For k As Integer = 1 To gotViews
2123: Dim vw As Object = sh.DrawingViews.Item(k)
2124: Dim cap As String = ""
2125: If CInt(vw.DrawingViewType) = 4 Then
                        Try
                            cap = " caption " & CStr(vw.CaptionDisplayedTextPrimary)
                        Catch ex As Exception
                        End Try
                    End If
                    types.Add(CStr(CInt(vw.DrawingViewType)) & "@" & CStr(Math.Round(CDbl(vw.ScaleFactor), 4)) & cap)
                Next
                notes.Add("sheet " & CStr(i + 1) & " " & CStr(sd("size")) & " " & CStr(sd("orientation")) & " " & CStr(Math.Round(CDbl(sh.SheetSetup.SheetWidth) * 1000, 1)) & "x" & CStr(Math.Round(CDbl(sh.SheetSetup.SheetHeight) * 1000, 1)) & " mm, view type@scale: " & String.Join(", ", types.ToArray()))
2134: Dim expectScales As New List(Of Double)()
2135: Dim baseScale As Double = 1.0
                For Each vv As Object In DList(sd("views"))
2137: Dim v As Dictionary(Of String, Object) = DDict(vv)
2138: If DHas(v, "scale") Then
                        expectScales.Add(DScale(v("scale")))
2140: If CStr(v("type")) = "base" Then baseScale = DScale(v("scale"))
                    ElseIf CStr(v("type")) = "projected" OrElse CStr(v("type")) = "section" Then
                        expectScales.Add(baseScale)
                    End If
                Next
2145: Dim gotDims As Integer = CInt(sh.Dimensions.Count)
                dimsTotal += gotDims
2147: Dim expectDims As Integer = DList(sd("dimensions")).Length
2148: If gotDims <> expectDims Then problems.Add("sheet " & CStr(i + 1) & " dimensions: read back " & CStr(gotDims) & ", expected " & CStr(expectDims))
2149: If DHas(sd, "note") Then
2150: Dim found As Boolean = False
                    For k As Integer = 1 To CInt(sh.Balloons.Count)
2152: If CStr(sh.Balloons.Item(k).BalloonText).Contains(CStr(DDict(sd("note"))("text"))) Then found = True
                    Next
2154: If Not found Then problems.Add("note text " & CStr(DDict(sd("note"))("text")) & " not found on the reopened sheet")
                End If
2156: If DHas(sd, "parts_list") Then
2157: Dim plc As Integer = 0
                    For Each holder As Object In New Object() {doc, sh}
                        Try
                            plc = Math.Max(plc, CInt(holder.PartsLists.Count))
                        Catch ex As Exception
                        End Try
                    Next
2164: If plc < 1 Then problems.Add("parts list missing after reopen")
2165: Dim expectBalloons As Integer = DList(sd("balloons")).Length
2166: If expectBalloons > 0 Then
2167: Dim bc As Integer = CInt(sh.Balloons.Count)
2168: If bc < expectBalloons Then problems.Add("balloons: read back " & CStr(bc) & ", expected " & CStr(expectBalloons))
                    End If
                End If
                ' dimension values as stored
2172: Dim stored As New List(Of String)()
                For k As Integer = 1 To gotDims
2174: Dim dm As Object = sh.Dimensions.Item(k)
                    stored.Add(CStr(Math.Round(CDbl(dm.Value) * 1000, 4)))
                Next
                notes.Add("sheet " & CStr(i + 1) & " dimension values as stored (m x 1000; an angle is in radians x 1000): " & String.Join(", ", stored.ToArray()))
2178: Dim recorded As Integer = 0
                For Each rec As Object In dimRecords
                    recorded += 1
                Next
            Next
2183: Dim tbd As Object = data("title_block")
2184: If TypeOf tbd Is Dictionary(Of String, Object) Then
2185: Dim t2 As Dictionary(Of String, Object) = DDict(tbd)
2186: If DHas(t2, "title") AndAlso CStr(doc.SummaryInfo.Title) <> CStr(t2("title")) Then problems.Add("title: read back " & CStr(doc.SummaryInfo.Title) & ", expected " & CStr(t2("title")))
2187: If DHas(t2, "part_number") AndAlso CStr(doc.SummaryInfo.DocumentNumber) <> CStr(t2("part_number")) Then problems.Add("part number: read back " & CStr(doc.SummaryInfo.DocumentNumber) & ", expected " & CStr(t2("part_number")))
2188: If DHas(t2, "designer") AndAlso CStr(doc.SummaryInfo.Manager) <> CStr(t2("designer")) Then problems.Add("designer: read back " & CStr(doc.SummaryInfo.Manager) & ", expected " & CStr(t2("designer")))
            End If
            notes.Add("author/company read back: " & CStr(doc.SummaryInfo.Author) & " / " & CStr(doc.SummaryInfo.Company))
        Finally
2192: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
        End Try
2194: Return problems
    End Function

    Public Sub Run(ByVal output As String, ByVal payload As String)
2198: Dim app As Object = System.Runtime.InteropServices.Marshal.GetActiveObject("SolidEdge.Application")
2199: Dim oldAlerts As Boolean = CBool(app.DisplayAlerts)
2200: Dim serializer As New JavaScriptSerializer()
        serializer.MaxJsonLength = Integer.MaxValue
2202: Dim rows As New List(Of Object)()
        acceptedMeasurements.Clear()
        Try
            app.DisplayAlerts = False
2206: Dim version As String = CStr(app.Version)
2207: Dim parts As String() = version.Split("."c)
2208: If parts.Length <> 4 Then Throw New Exception("Expected Solid Edge aa.bb.cc.dd version")
2209: Dim build As String = parts(2) & "." & parts(3)
            ' Never reuse, empty or overwrite an existing folder: take the first free build_solidedge-<version>[-n].
2211: Dim stem As String = "build_solidedge-SolidEdge-" & BuilderVersion
2212: Dim attempt As Integer = 1
            Do
                RunFolder = Path.Combine(output, If(attempt = 1, stem, stem & "-" & CStr(attempt)))
2215: If Not Directory.Exists(RunFolder) AndAlso Not File.Exists(RunFolder) AndAlso Not File.Exists(RunFolder & ".zip") Then Exit Do
                attempt += 1
            Loop
            Directory.CreateDirectory(RunFolder)
            RunFolder = Path.GetFullPath(RunFolder)
            LogMessage("Output folder: " & RunFolder)
            For Each design As Object In CType(serializer.DeserializeObject(payload), Object())
2222: Dim id As String = CStr(design("id"))
                currentRecipe=id
2224: Dim row As New Dictionary(Of String, Object) From {{"id", id}, {"app", "SolidEdge"}, {"version", version}, {"build", build}, {"output", System.IO.Path.GetFileName(RunFolder)}, {"status", "not_scripted"}, {"error", CStr(design("why_not"))}, {"files", New String() {}}, {"seconds", 0.0}}
2225: Dim nativeSuffix As String = CStr(design("suffix"))
2226: Dim clock As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
2227: Dim doc As Object = Nothing
                Try
2229: If CBool(design("scripted")) AndAlso design.ContainsKey("draft") Then
                        DDraftRun(app, id, CType(design("draft"), Dictionary(Of String, Object)), row)
                        row("status") = "ok"
                        row("error") = ""
                    ElseIf CBool(design("scripted")) Then
2234: stepName = "Documents.Add"
2235: doc = app.Documents.Add(CStr(design("progid")))
2236: stepName = "ModelingMode"
2237: If CStr(design("suffix")) <> ".asm" Then doc.ModelingMode = 2
2238: stepName = "runtime interop"
                        InitializeInterop(app)
2240: If nativeSuffix=".asm" Then
                            stepName="privacy/initial assembly save"
2242: BlankProperties(doc)
2243: doc.SaveAs(Path.Combine(RunFolder,id & nativeSuffix))
                        End If
2245: BuildDesign(doc, id)
2246: If nativeSuffix=".asm" Then row("measured")=New Dictionary(Of String,Object) From {{"components",CInt(doc.Occurrences.Count)},{"relationships",CInt(doc.Relations3d.Count)},{"joints",jointRecords.ToArray()}}
2247: stepName = "measure/expect"
2248: If nativeSuffix <> ".asm" Then
2249: Dim measured As Dictionary(Of String, Object) = MeasurePart(doc)
2250: If nativeSuffix=".psm" Then MeasureSheet(doc,measured)
                            row("measured") = measured
2252: Dim misses As List(Of String) = CompareExpected(measured, design("expect"))
                            CompareTwin(id,measured,design("expect"),misses)
                            row("mismatches") = misses
2255: If misses.Count > 0 Then
                                row("status") = "fail"
2257: Throw New Exception(String.Join("; ", misses.ToArray()))
                            End If
                        End If
2260: stepName = "privacy/native"
2261: BlankProperties(doc)
2262: stepName = "SaveAs/native"
2263: doc.SaveAs(Path.Combine(RunFolder, id & nativeSuffix))
2264: stepName = "privacy/STEP"
2265: BlankProperties(doc)
2266: stepName = "SaveAs/STEP"
2267: doc.SaveAs(Path.Combine(RunFolder, id & ".step"))
                        For Each suffix As String In New String() {nativeSuffix, ".step"}
2269: Dim saved As New FileInfo(Path.Combine(RunFolder, id & suffix))
2270: If Not saved.Exists OrElse saved.Length = 0 Then Throw New Exception("Save did not produce " & id & suffix)
                        Next
                        row("status") = "ok"
                        row("error") = ""
                        row("files") = New String() {id & nativeSuffix, id & ".step"}
2275: If nativeSuffix<>".asm" Then acceptedMeasurements(id)=CType(row("measured"),Dictionary(Of String,Object))
                    End If
                Catch ex As Exception
                    LogDispatchFailure(ex, stepName)
2279: Dim location As Integer = Erl()
2280: If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
2281: Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex)
                    File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
2283: If CStr(row("status")) <> "fail" Then row("status") = If(ex.Data.Contains("ExpectationMismatch"),"fail","failed")
2284: If nativeSuffix=".asm" Then row("joints")=jointRecords.ToArray()
                    row("error") = errorText
                Finally
2287: If doc IsNot Nothing Then
                        Try
2289: stepName = "Close"
2290: doc.Close(False, System.Reflection.Missing.Value, False)
                        Catch ex As Exception
2292: Dim errorText As String = id & ": Close: line " & CStr(Erl()) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = If(CStr(row("error")) = "", errorText, CStr(row("error")) & "; " & errorText)
                        End Try
                    End If
2298: If CStr(row("status")) = "ok" AndAlso nativeSuffix <> ".dft" Then
                        Try
                            Readback(app, id, nativeSuffix, row)
                        Catch ex As Exception
2302: Dim location As Integer = Erl()
2303: If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
2304: Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = errorText
                        End Try
                    End If
2310: If CStr(row("status")) = "failed" OrElse CStr(row("status")) = "fail" Then
                        ' Close first: Windows may lock a partially saved document.
                        For Each suffix As String In New String() {nativeSuffix, ".step", ".pdf", ".dxf", ".zip"}
                            Try
                                File.Delete(Path.Combine(RunFolder, id & suffix))
                            Catch ex As Exception
2316: Dim errorText As String = id & ": cleanup: line " & CStr(Erl()) & ": " & SafeError(ex)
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
2338: Dim arc10, arc6, arc8, axial18, axis12, axis7, axisline11, axisline6, bend18, chamfer14, chamfer15, chamfer16, circle10, circle14, circle15, circle16, circle4, circle5, componentmodel12, componentmodel15, componentmodel19, componentmodel22, componentmodel6, componentmodel9, corner13, diagnostic13, diagnostic16, dimension11, dimension12, dimension13, dimension14, dimension15, dimension16, dimension17, dimension18, dimension19, dimension20, dimension21, dimension22, dimension24, dimension25, dimension5, dimension6, dimension7, dimension8, dimension9, edge10, edge12, edge13, edge14, edge15, edge16, edge23, edge26, edge27, edge28, edge29, edge7, extent13, face10, face12, face13, face14, face15, face16, face17, face19, face20, face23, face7, face9, feature10, feature12, feature14, feature16, feature18, feature19, feature20, feature22, feature24, feature25, feature27, feature7, feature8, feature9, filename1, filename4, flange14, flange17, ground3, ground6, hem17, hole16, hole19, hole20, hole24, hole26, holedata15, holedata18, holedata19, holedata23, holedata25, line10, line11, line12, line13, line14, line15, line16, line17, line18, line19, line20, line21, line22, line23, line4, line5, line6, line7, line8, line9, mirror20, mirror27, mirror28, mirror33, model, occurrence2, occurrence5, path1, pattern19, pattern22, pattern23, plane1, plane10, plane11, plane12, plane13, plane14, plane15, plane16, plane17, plane18, plane19, plane2, plane20, plane21, plane22, plane24, plane25, plane26, plane27, plane3, plane32, plane4, plane5, point13, point16, point17, point21, point23, profile12, profile13, profile14, profile15, profile16, profile19, profile20, profile22, profile3, profile4, profile7, ps11, ps12, ps13, ps14, ps15, ps18, ps19, ps2, ps21, ps3, ps6, reference11, reference14, reference17, reference21, reference24, reference8, relation12, relation25, round13, round14, round15, round16, round17, round30, spline4, thinwall13, unbend16, validation10, validation12, validation14, validation16, validation17, validation18, validation21, validation22, validation23, validation24, validation26, validation5, validation6, validation7, validation8, vertex14, vertex15, volume11, volume12, volume13, volume14, volume15, volume16, volume17, volume18, volume19, volume20, volume21, volume23, volume24, volume25, volume26, volume27, volume28, volume29, volume31, volume34, volume6, volume7, volume8, volume9, width114, width215 As Object
2339: Dim array1, array10, array100, array101, array102, array103, array104, array105, array106, array107, array108, array109, array11, array110, array111, array112, array113, array114, array115, array116, array117, array118, array119, array12, array120, array121, array122, array123, array124, array125, array126, array127, array128, array129, array13, array130, array131, array132, array133, array134, array135, array136, array137, array138, array139, array14, array140, array141, array142, array143, array144, array145, array146, array147, array148, array149, array15, array150, array151, array152, array153, array154, array155, array156, array157, array158, array159, array16, array160, array161, array162, array163, array164, array165, array166, array167, array168, array169, array17, array170, array171, array172, array173, array174, array175, array176, array177, array178, array179, array18, array180, array181, array182, array183, array184, array185, array186, array187, array188, array189, array19, array190, array191, array192, array193, array194, array195, array196, array197, array198, array199, array2, array20, array200, array201, array202, array203, array204, array205, array206, array207, array208, array209, array21, array210, array211, array212, array213, array22, array23, array24, array25, array26, array27, array28, array29, array3, array30, array31, array32, array33, array34, array35, array36, array37, array38, array39, array4, array40, array41, array42, array43, array44, array45, array46, array47, array48, array49, array5, array50, array51, array52, array53, array54, array55, array56, array57, array58, array59, array6, array60, array61, array62, array63, array64, array65, array66, array67, array68, array69, array7, array70, array71, array72, array73, array74, array75, array76, array77, array78, array79, array8, array80, array81, array82, array83, array84, array85, array86, array87, array88, array89, array9, array90, array91, array92, array93, array94, array95, array96, array97, array98, array99 As Array
        Try
        flangeDiagnosticText = ""
        jointRecords.Clear()
        Select Case id
            Case "P01a"
2345: stepName = "helpers.BasePlane"
2346: plane1 = BasePlane(doc, "XY")
2347: stepName = "doc.ProfileSets.Add"
2348: ps2 = doc.ProfileSets.Add()
2349: stepName = "ps2.Profiles.Add"
2350: profile3 = ps2.Profiles.Add(plane1)
2351: stepName = "profile3.Lines2d.AddBy2Points"
2352: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2353: stepName = "profile3.Lines2d.AddBy2Points"
2354: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2355: stepName = "profile3.Lines2d.AddBy2Points"
2356: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2357: stepName = "profile3.Lines2d.AddBy2Points"
2358: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2359: stepName = "profile3.Relations2d.AddKeypoint"
2360: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2361: stepName = "profile3.Relations2d.AddKeypoint"
2362: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2363: stepName = "profile3.Relations2d.AddKeypoint"
2364: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2365: stepName = "profile3.Relations2d.AddKeypoint"
2366: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2367: stepName = "profile3.Relations2d.AddFix"
2368: profile3.Relations2d.AddFix(line4)
2369: stepName = "profile3.Relations2d.AddFix"
2370: profile3.Relations2d.AddFix(line6)
2371: stepName = "profile3.Dimensions.Constraint"
2372: profile3.Dimensions.Constraint = False
2373: stepName = "profile3.Dimensions.AddLength"
2374: dimension8 = profile3.Dimensions.AddLength(line4)
2375: stepName = "profile3.Dimensions.AddLength"
2376: dimension9 = profile3.Dimensions.AddLength(line5)
2377: stepName = "profile3.End"
2378: validation10 = profile3.[End](12)
2379: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2380: stepName = "profile3.Visible"
2381: profile3.Visible = False
2382: stepName = "helpers.BodyVolume"
2383: volume11 = BodyVolume(doc)
2384: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2385: array1 = TypedArray("Profile", New Object() {profile3})
2386: model = doc.Models.AddFiniteExtrudedProtrusion(1, array1, PlaneSide(plane1, 2, 2), 0.01)
2387: stepName = "helpers.CheckFeature"
2388: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2389: stepName = "model.ExtrudedProtrusions.Item"
2390: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P01b"
2392: stepName = "helpers.BasePlane"
2393: plane1 = BasePlane(doc, "XY")
2394: stepName = "doc.ProfileSets.Add"
2395: ps2 = doc.ProfileSets.Add()
2396: stepName = "ps2.Profiles.Add"
2397: profile3 = ps2.Profiles.Add(plane1)
2398: stepName = "profile3.Lines2d.AddBy2Points"
2399: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2400: stepName = "profile3.Lines2d.AddBy2Points"
2401: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2402: stepName = "profile3.Lines2d.AddBy2Points"
2403: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2404: stepName = "profile3.Lines2d.AddBy2Points"
2405: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2406: stepName = "profile3.Relations2d.AddKeypoint"
2407: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2408: stepName = "profile3.Relations2d.AddKeypoint"
2409: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2410: stepName = "profile3.Relations2d.AddKeypoint"
2411: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2412: stepName = "profile3.Relations2d.AddKeypoint"
2413: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2414: stepName = "profile3.Relations2d.AddFix"
2415: profile3.Relations2d.AddFix(line4)
2416: stepName = "profile3.Relations2d.AddFix"
2417: profile3.Relations2d.AddFix(line6)
2418: stepName = "profile3.Dimensions.Constraint"
2419: profile3.Dimensions.Constraint = False
2420: stepName = "profile3.Dimensions.AddLength"
2421: dimension8 = profile3.Dimensions.AddLength(line4)
2422: stepName = "profile3.Dimensions.AddLength"
2423: dimension9 = profile3.Dimensions.AddLength(line5)
2424: stepName = "profile3.End"
2425: validation10 = profile3.[End](12)
2426: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2427: stepName = "profile3.Visible"
2428: profile3.Visible = False
2429: stepName = "helpers.BodyVolume"
2430: volume11 = BodyVolume(doc)
2431: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2432: array2 = TypedArray("Profile", New Object() {profile3})
2433: model = doc.Models.AddFiniteExtrudedProtrusion(1, array2, PlaneSide(plane1, 2, 2), 0.012)
2434: stepName = "helpers.CheckFeature"
2435: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2436: stepName = "model.ExtrudedProtrusions.Item"
2437: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P02a"
2439: stepName = "helpers.BasePlane"
2440: plane1 = BasePlane(doc, "XZ")
2441: stepName = "doc.ProfileSets.Add"
2442: ps2 = doc.ProfileSets.Add()
2443: stepName = "ps2.Profiles.Add"
2444: profile3 = ps2.Profiles.Add(plane1)
2445: stepName = "profile3.Lines2d.AddBy2Points"
2446: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
2447: stepName = "profile3.Lines2d.AddBy2Points"
2448: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
2449: stepName = "profile3.Lines2d.AddBy2Points"
2450: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
2451: stepName = "profile3.Lines2d.AddBy2Points"
2452: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
2453: stepName = "profile3.Relations2d.AddKeypoint"
2454: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2455: stepName = "profile3.Relations2d.AddKeypoint"
2456: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2457: stepName = "profile3.Relations2d.AddKeypoint"
2458: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2459: stepName = "profile3.Relations2d.AddKeypoint"
2460: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2461: stepName = "profile3.Relations2d.AddFix"
2462: profile3.Relations2d.AddFix(line4)
2463: stepName = "profile3.Relations2d.AddFix"
2464: profile3.Relations2d.AddFix(line6)
2465: stepName = "profile3.Dimensions.Constraint"
2466: profile3.Dimensions.Constraint = False
2467: stepName = "profile3.Dimensions.AddLength"
2468: dimension8 = profile3.Dimensions.AddLength(line4)
2469: stepName = "profile3.Dimensions.AddLength"
2470: dimension9 = profile3.Dimensions.AddLength(line5)
2471: stepName = "profile3.End"
2472: validation10 = profile3.[End](12)
2473: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2474: stepName = "profile3.Visible"
2475: profile3.Visible = False
2476: stepName = "profile3.Lines2d.AddBy2Points"
2477: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
2478: stepName = "profile3.SetAxisOfRevolution"
2479: axis12 = profile3.SetAxisOfRevolution(axisline11)
2480: stepName = "helpers.BodyVolume"
2481: volume13 = BodyVolume(doc)
2482: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
2483: array3 = TypedArray("Profile", New Object() {profile3})
2484: model = doc.Models.AddFiniteRevolvedProtrusion(1, array3, axis12, 2, 6.283185307179586)
2485: stepName = "helpers.CheckFeature"
2486: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
2487: stepName = "model.RevolvedProtrusions.Item"
2488: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P02b"
2490: stepName = "helpers.BasePlane"
2491: plane1 = BasePlane(doc, "XZ")
2492: stepName = "doc.ProfileSets.Add"
2493: ps2 = doc.ProfileSets.Add()
2494: stepName = "ps2.Profiles.Add"
2495: profile3 = ps2.Profiles.Add(plane1)
2496: stepName = "profile3.Lines2d.AddBy2Points"
2497: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
2498: stepName = "profile3.Lines2d.AddBy2Points"
2499: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
2500: stepName = "profile3.Lines2d.AddBy2Points"
2501: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
2502: stepName = "profile3.Lines2d.AddBy2Points"
2503: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
2504: stepName = "profile3.Relations2d.AddKeypoint"
2505: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2506: stepName = "profile3.Relations2d.AddKeypoint"
2507: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2508: stepName = "profile3.Relations2d.AddKeypoint"
2509: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2510: stepName = "profile3.Relations2d.AddKeypoint"
2511: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2512: stepName = "profile3.Relations2d.AddFix"
2513: profile3.Relations2d.AddFix(line4)
2514: stepName = "profile3.Relations2d.AddFix"
2515: profile3.Relations2d.AddFix(line6)
2516: stepName = "profile3.Dimensions.Constraint"
2517: profile3.Dimensions.Constraint = False
2518: stepName = "profile3.Dimensions.AddLength"
2519: dimension8 = profile3.Dimensions.AddLength(line4)
2520: stepName = "profile3.Dimensions.AddLength"
2521: dimension9 = profile3.Dimensions.AddLength(line5)
2522: stepName = "profile3.End"
2523: validation10 = profile3.[End](12)
2524: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2525: stepName = "profile3.Visible"
2526: profile3.Visible = False
2527: stepName = "profile3.Lines2d.AddBy2Points"
2528: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
2529: stepName = "profile3.SetAxisOfRevolution"
2530: axis12 = profile3.SetAxisOfRevolution(axisline11)
2531: stepName = "helpers.BodyVolume"
2532: volume13 = BodyVolume(doc)
2533: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
2534: array4 = TypedArray("Profile", New Object() {profile3})
2535: model = doc.Models.AddFiniteRevolvedProtrusion(1, array4, axis12, 2, 4.71238898038469)
2536: stepName = "helpers.CheckFeature"
2537: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
2538: stepName = "model.RevolvedProtrusions.Item"
2539: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P03a"
2541: stepName = "helpers.BasePlane"
2542: plane1 = BasePlane(doc, "XY")
2543: stepName = "doc.ProfileSets.Add"
2544: ps2 = doc.ProfileSets.Add()
2545: stepName = "ps2.Profiles.Add"
2546: profile3 = ps2.Profiles.Add(plane1)
2547: stepName = "profile3.Lines2d.AddBy2Points"
2548: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2549: stepName = "profile3.Lines2d.AddBy2Points"
2550: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2551: stepName = "profile3.Lines2d.AddBy2Points"
2552: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2553: stepName = "profile3.Lines2d.AddBy2Points"
2554: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2555: stepName = "profile3.Relations2d.AddKeypoint"
2556: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2557: stepName = "profile3.Relations2d.AddKeypoint"
2558: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2559: stepName = "profile3.Relations2d.AddKeypoint"
2560: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2561: stepName = "profile3.Relations2d.AddKeypoint"
2562: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2563: stepName = "profile3.Relations2d.AddFix"
2564: profile3.Relations2d.AddFix(line4)
2565: stepName = "profile3.Relations2d.AddFix"
2566: profile3.Relations2d.AddFix(line6)
2567: stepName = "profile3.Dimensions.Constraint"
2568: profile3.Dimensions.Constraint = False
2569: stepName = "profile3.Dimensions.AddLength"
2570: dimension8 = profile3.Dimensions.AddLength(line4)
2571: stepName = "profile3.Dimensions.AddLength"
2572: dimension9 = profile3.Dimensions.AddLength(line5)
2573: stepName = "profile3.End"
2574: validation10 = profile3.[End](12)
2575: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2576: stepName = "profile3.Visible"
2577: profile3.Visible = False
2578: stepName = "helpers.BodyVolume"
2579: volume11 = BodyVolume(doc)
2580: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2581: array5 = TypedArray("Profile", New Object() {profile3})
2582: model = doc.Models.AddFiniteExtrudedProtrusion(1, array5, PlaneSide(plane1, 2, 2), 0.01)
2583: stepName = "helpers.CheckFeature"
2584: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2585: stepName = "model.ExtrudedProtrusions.Item"
2586: feature12 = model.ExtrudedProtrusions.Item(1)
2587: stepName = "helpers.FaceAt"
2588: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
2589: stepName = "doc.RefPlanes.AddParallelByDistance"
2590: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2591: stepName = "doc.ProfileSets.Add"
2592: ps15 = doc.ProfileSets.Add()
2593: stepName = "ps15.Profiles.Add"
2594: profile16 = ps15.Profiles.Add(plane14)
2595: stepName = "profile16.Holes2d.Add"
2596: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
2597: stepName = "profile16.End"
2598: validation18 = profile16.[End](1)
2599: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
2600: stepName = "profile16.Visible"
2601: profile16.Visible = False
2602: stepName = "doc.HoleDataCollection.Add"
2603: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
2604: stepName = "helpers.BodyVolume"
2605: volume21 = BodyVolume(doc)
2606: stepName = "model.Holes.AddThroughAll"
2607: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
2608: stepName = "helpers.CheckFeature"
2609: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P03b"
2611: stepName = "helpers.BasePlane"
2612: plane1 = BasePlane(doc, "XY")
2613: stepName = "doc.ProfileSets.Add"
2614: ps2 = doc.ProfileSets.Add()
2615: stepName = "ps2.Profiles.Add"
2616: profile3 = ps2.Profiles.Add(plane1)
2617: stepName = "profile3.Lines2d.AddBy2Points"
2618: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2619: stepName = "profile3.Lines2d.AddBy2Points"
2620: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2621: stepName = "profile3.Lines2d.AddBy2Points"
2622: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2623: stepName = "profile3.Lines2d.AddBy2Points"
2624: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2625: stepName = "profile3.Relations2d.AddKeypoint"
2626: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2627: stepName = "profile3.Relations2d.AddKeypoint"
2628: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2629: stepName = "profile3.Relations2d.AddKeypoint"
2630: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2631: stepName = "profile3.Relations2d.AddKeypoint"
2632: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2633: stepName = "profile3.Relations2d.AddFix"
2634: profile3.Relations2d.AddFix(line4)
2635: stepName = "profile3.Relations2d.AddFix"
2636: profile3.Relations2d.AddFix(line6)
2637: stepName = "profile3.Dimensions.Constraint"
2638: profile3.Dimensions.Constraint = False
2639: stepName = "profile3.Dimensions.AddLength"
2640: dimension8 = profile3.Dimensions.AddLength(line4)
2641: stepName = "profile3.Dimensions.AddLength"
2642: dimension9 = profile3.Dimensions.AddLength(line5)
2643: stepName = "profile3.End"
2644: validation10 = profile3.[End](12)
2645: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2646: stepName = "profile3.Visible"
2647: profile3.Visible = False
2648: stepName = "helpers.BodyVolume"
2649: volume11 = BodyVolume(doc)
2650: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2651: array6 = TypedArray("Profile", New Object() {profile3})
2652: model = doc.Models.AddFiniteExtrudedProtrusion(1, array6, PlaneSide(plane1, 2, 2), 0.01)
2653: stepName = "helpers.CheckFeature"
2654: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2655: stepName = "model.ExtrudedProtrusions.Item"
2656: feature12 = model.ExtrudedProtrusions.Item(1)
2657: stepName = "helpers.FaceAt"
2658: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
2659: stepName = "doc.RefPlanes.AddParallelByDistance"
2660: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2661: stepName = "doc.ProfileSets.Add"
2662: ps15 = doc.ProfileSets.Add()
2663: stepName = "ps15.Profiles.Add"
2664: profile16 = ps15.Profiles.Add(plane14)
2665: stepName = "profile16.Holes2d.Add"
2666: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
2667: stepName = "profile16.End"
2668: validation18 = profile16.[End](1)
2669: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
2670: stepName = "profile16.Visible"
2671: profile16.Visible = False
2672: stepName = "doc.HoleDataCollection.Add"
2673: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igCounterboreHole"), 0.005, 0.009, 0.003, 0.0, 0.0, 0)
2674: stepName = "helpers.BodyVolume"
2675: volume21 = BodyVolume(doc)
2676: stepName = "model.Holes.AddThroughAll"
2677: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
2678: stepName = "helpers.CheckFeature"
2679: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P04a"
2681: stepName = "helpers.BasePlane"
2682: plane1 = BasePlane(doc, "XY")
2683: stepName = "doc.ProfileSets.Add"
2684: ps2 = doc.ProfileSets.Add()
2685: stepName = "ps2.Profiles.Add"
2686: profile3 = ps2.Profiles.Add(plane1)
2687: stepName = "profile3.Lines2d.AddBy2Points"
2688: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2689: stepName = "profile3.Lines2d.AddBy2Points"
2690: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2691: stepName = "profile3.Lines2d.AddBy2Points"
2692: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2693: stepName = "profile3.Lines2d.AddBy2Points"
2694: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2695: stepName = "profile3.Relations2d.AddKeypoint"
2696: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2697: stepName = "profile3.Relations2d.AddKeypoint"
2698: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2699: stepName = "profile3.Relations2d.AddKeypoint"
2700: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2701: stepName = "profile3.Relations2d.AddKeypoint"
2702: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2703: stepName = "profile3.Relations2d.AddFix"
2704: profile3.Relations2d.AddFix(line4)
2705: stepName = "profile3.Relations2d.AddFix"
2706: profile3.Relations2d.AddFix(line6)
2707: stepName = "profile3.Dimensions.Constraint"
2708: profile3.Dimensions.Constraint = False
2709: stepName = "profile3.Dimensions.AddLength"
2710: dimension8 = profile3.Dimensions.AddLength(line4)
2711: stepName = "profile3.Dimensions.AddLength"
2712: dimension9 = profile3.Dimensions.AddLength(line5)
2713: stepName = "profile3.End"
2714: validation10 = profile3.[End](12)
2715: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2716: stepName = "profile3.Visible"
2717: profile3.Visible = False
2718: stepName = "helpers.BodyVolume"
2719: volume11 = BodyVolume(doc)
2720: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2721: array7 = TypedArray("Profile", New Object() {profile3})
2722: model = doc.Models.AddFiniteExtrudedProtrusion(1, array7, PlaneSide(plane1, 2, 2), 0.01)
2723: stepName = "helpers.CheckFeature"
2724: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2725: stepName = "model.ExtrudedProtrusions.Item"
2726: feature12 = model.ExtrudedProtrusions.Item(1)
2727: stepName = "helpers.EdgeAt"
2728: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
2729: stepName = "helpers.BodyVolume"
2730: volume15 = BodyVolume(doc)
2731: stepName = "model.Rounds.Add"
2732: array8 = TypedArray("Edge", New Object() {edge13})
2733: array9 = TypedArray("Double", New Object() {0.002})
2734: round14 = model.Rounds.Add(1, array8, array9)
2735: stepName = "helpers.CheckFeature"
2736: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04b"
2738: stepName = "helpers.BasePlane"
2739: plane1 = BasePlane(doc, "XY")
2740: stepName = "doc.ProfileSets.Add"
2741: ps2 = doc.ProfileSets.Add()
2742: stepName = "ps2.Profiles.Add"
2743: profile3 = ps2.Profiles.Add(plane1)
2744: stepName = "profile3.Lines2d.AddBy2Points"
2745: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2746: stepName = "profile3.Lines2d.AddBy2Points"
2747: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2748: stepName = "profile3.Lines2d.AddBy2Points"
2749: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2750: stepName = "profile3.Lines2d.AddBy2Points"
2751: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2752: stepName = "profile3.Relations2d.AddKeypoint"
2753: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2754: stepName = "profile3.Relations2d.AddKeypoint"
2755: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2756: stepName = "profile3.Relations2d.AddKeypoint"
2757: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2758: stepName = "profile3.Relations2d.AddKeypoint"
2759: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2760: stepName = "profile3.Relations2d.AddFix"
2761: profile3.Relations2d.AddFix(line4)
2762: stepName = "profile3.Relations2d.AddFix"
2763: profile3.Relations2d.AddFix(line6)
2764: stepName = "profile3.Dimensions.Constraint"
2765: profile3.Dimensions.Constraint = False
2766: stepName = "profile3.Dimensions.AddLength"
2767: dimension8 = profile3.Dimensions.AddLength(line4)
2768: stepName = "profile3.Dimensions.AddLength"
2769: dimension9 = profile3.Dimensions.AddLength(line5)
2770: stepName = "profile3.End"
2771: validation10 = profile3.[End](12)
2772: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2773: stepName = "profile3.Visible"
2774: profile3.Visible = False
2775: stepName = "helpers.BodyVolume"
2776: volume11 = BodyVolume(doc)
2777: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2778: array10 = TypedArray("Profile", New Object() {profile3})
2779: model = doc.Models.AddFiniteExtrudedProtrusion(1, array10, PlaneSide(plane1, 2, 2), 0.01)
2780: stepName = "helpers.CheckFeature"
2781: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2782: stepName = "model.ExtrudedProtrusions.Item"
2783: feature12 = model.ExtrudedProtrusions.Item(1)
2784: stepName = "helpers.EdgeAt"
2785: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
2786: stepName = "helpers.BodyVolume"
2787: volume15 = BodyVolume(doc)
2788: stepName = "model.Rounds.Add"
2789: array11 = TypedArray("Edge", New Object() {edge13})
2790: array12 = TypedArray("Double", New Object() {0.003})
2791: round14 = model.Rounds.Add(1, array11, array12)
2792: stepName = "helpers.CheckFeature"
2793: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04c"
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
2835: array13 = TypedArray("Profile", New Object() {profile3})
2836: model = doc.Models.AddFiniteExtrudedProtrusion(1, array13, PlaneSide(plane1, 2, 2), 0.01)
2837: stepName = "helpers.CheckFeature"
2838: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2839: stepName = "model.ExtrudedProtrusions.Item"
2840: feature12 = model.ExtrudedProtrusions.Item(1)
2841: stepName = "helpers.EdgeAt"
2842: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
2843: stepName = "helpers.EdgeAt"
2844: edge14 = EdgeAt(model, -0.01, 0.015, 0.005, 2)
2845: stepName = "helpers.BodyVolume"
2846: volume16 = BodyVolume(doc)
2847: stepName = "model.Rounds.Add"
2848: array14 = TypedArray("Edge", New Object() {edge13, edge14})
2849: array15 = TypedArray("Double", New Object() {0.002, 0.002})
2850: round15 = model.Rounds.Add(2, array14, array15)
2851: stepName = "helpers.CheckFeature"
2852: CheckFeature(doc, round15, volume16, "change", "model.Rounds.Add", False)
            Case "P04d"
2854: stepName = "helpers.BasePlane"
2855: plane1 = BasePlane(doc, "XY")
2856: stepName = "doc.ProfileSets.Add"
2857: ps2 = doc.ProfileSets.Add()
2858: stepName = "ps2.Profiles.Add"
2859: profile3 = ps2.Profiles.Add(plane1)
2860: stepName = "profile3.Lines2d.AddBy2Points"
2861: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2862: stepName = "profile3.Lines2d.AddBy2Points"
2863: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2864: stepName = "profile3.Lines2d.AddBy2Points"
2865: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2866: stepName = "profile3.Lines2d.AddBy2Points"
2867: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2868: stepName = "profile3.Relations2d.AddKeypoint"
2869: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2870: stepName = "profile3.Relations2d.AddKeypoint"
2871: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2872: stepName = "profile3.Relations2d.AddKeypoint"
2873: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2874: stepName = "profile3.Relations2d.AddKeypoint"
2875: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2876: stepName = "profile3.Relations2d.AddFix"
2877: profile3.Relations2d.AddFix(line4)
2878: stepName = "profile3.Relations2d.AddFix"
2879: profile3.Relations2d.AddFix(line6)
2880: stepName = "profile3.Dimensions.Constraint"
2881: profile3.Dimensions.Constraint = False
2882: stepName = "profile3.Dimensions.AddLength"
2883: dimension8 = profile3.Dimensions.AddLength(line4)
2884: stepName = "profile3.Dimensions.AddLength"
2885: dimension9 = profile3.Dimensions.AddLength(line5)
2886: stepName = "profile3.End"
2887: validation10 = profile3.[End](12)
2888: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2889: stepName = "profile3.Visible"
2890: profile3.Visible = False
2891: stepName = "helpers.BodyVolume"
2892: volume11 = BodyVolume(doc)
2893: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2894: array16 = TypedArray("Profile", New Object() {profile3})
2895: model = doc.Models.AddFiniteExtrudedProtrusion(1, array16, PlaneSide(plane1, 2, 2), 0.01)
2896: stepName = "helpers.CheckFeature"
2897: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2898: stepName = "model.ExtrudedProtrusions.Item"
2899: feature12 = model.ExtrudedProtrusions.Item(1)
2900: stepName = "helpers.EdgeAt"
2901: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
2902: stepName = "helpers.VertexAt"
2903: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
2904: stepName = "helpers.VertexAt"
2905: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
2906: stepName = "helpers.BodyVolume"
2907: volume17 = BodyVolume(doc)
2908: stepName = "model.Rounds.AddVariable"
2909: array17 = TypedArray("Edge", New Object() {edge13})
2910: array18 = TypedArray("Vertex", New Object() {vertex14, vertex15})
2911: array19 = TypedArray("Double", New Object() {0.001, 0.003})
2912: round16 = model.Rounds.AddVariable(1, array17, 2, array18, array19)
2913: stepName = "helpers.CheckFeature"
2914: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P04e"
2916: stepName = "helpers.BasePlane"
2917: plane1 = BasePlane(doc, "XY")
2918: stepName = "doc.ProfileSets.Add"
2919: ps2 = doc.ProfileSets.Add()
2920: stepName = "ps2.Profiles.Add"
2921: profile3 = ps2.Profiles.Add(plane1)
2922: stepName = "profile3.Lines2d.AddBy2Points"
2923: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2924: stepName = "profile3.Lines2d.AddBy2Points"
2925: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2926: stepName = "profile3.Lines2d.AddBy2Points"
2927: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2928: stepName = "profile3.Lines2d.AddBy2Points"
2929: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2930: stepName = "profile3.Relations2d.AddKeypoint"
2931: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2932: stepName = "profile3.Relations2d.AddKeypoint"
2933: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2934: stepName = "profile3.Relations2d.AddKeypoint"
2935: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2936: stepName = "profile3.Relations2d.AddKeypoint"
2937: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2938: stepName = "profile3.Relations2d.AddFix"
2939: profile3.Relations2d.AddFix(line4)
2940: stepName = "profile3.Relations2d.AddFix"
2941: profile3.Relations2d.AddFix(line6)
2942: stepName = "profile3.Dimensions.Constraint"
2943: profile3.Dimensions.Constraint = False
2944: stepName = "profile3.Dimensions.AddLength"
2945: dimension8 = profile3.Dimensions.AddLength(line4)
2946: stepName = "profile3.Dimensions.AddLength"
2947: dimension9 = profile3.Dimensions.AddLength(line5)
2948: stepName = "profile3.End"
2949: validation10 = profile3.[End](12)
2950: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2951: stepName = "profile3.Visible"
2952: profile3.Visible = False
2953: stepName = "helpers.BodyVolume"
2954: volume11 = BodyVolume(doc)
2955: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2956: array20 = TypedArray("Profile", New Object() {profile3})
2957: model = doc.Models.AddFiniteExtrudedProtrusion(1, array20, PlaneSide(plane1, 2, 2), 0.01)
2958: stepName = "helpers.CheckFeature"
2959: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2960: stepName = "model.ExtrudedProtrusions.Item"
2961: feature12 = model.ExtrudedProtrusions.Item(1)
2962: stepName = "helpers.EdgeAt"
2963: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
2964: stepName = "helpers.VertexAt"
2965: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
2966: stepName = "helpers.VertexAt"
2967: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
2968: stepName = "helpers.BodyVolume"
2969: volume17 = BodyVolume(doc)
2970: stepName = "model.Rounds.AddVariable"
2971: array21 = TypedArray("Edge", New Object() {edge13})
2972: array22 = TypedArray("Vertex", New Object() {vertex14, vertex15})
2973: array23 = TypedArray("Double", New Object() {0.003, 0.001})
2974: round16 = model.Rounds.AddVariable(1, array21, 2, array22, array23)
2975: stepName = "helpers.CheckFeature"
2976: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P05a"
2978: stepName = "helpers.BasePlane"
2979: plane1 = BasePlane(doc, "XY")
2980: stepName = "doc.ProfileSets.Add"
2981: ps2 = doc.ProfileSets.Add()
2982: stepName = "ps2.Profiles.Add"
2983: profile3 = ps2.Profiles.Add(plane1)
2984: stepName = "profile3.Lines2d.AddBy2Points"
2985: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2986: stepName = "profile3.Lines2d.AddBy2Points"
2987: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2988: stepName = "profile3.Lines2d.AddBy2Points"
2989: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2990: stepName = "profile3.Lines2d.AddBy2Points"
2991: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2992: stepName = "profile3.Relations2d.AddKeypoint"
2993: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2994: stepName = "profile3.Relations2d.AddKeypoint"
2995: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2996: stepName = "profile3.Relations2d.AddKeypoint"
2997: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2998: stepName = "profile3.Relations2d.AddKeypoint"
2999: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3000: stepName = "profile3.Relations2d.AddFix"
3001: profile3.Relations2d.AddFix(line4)
3002: stepName = "profile3.Relations2d.AddFix"
3003: profile3.Relations2d.AddFix(line6)
3004: stepName = "profile3.Dimensions.Constraint"
3005: profile3.Dimensions.Constraint = False
3006: stepName = "profile3.Dimensions.AddLength"
3007: dimension8 = profile3.Dimensions.AddLength(line4)
3008: stepName = "profile3.Dimensions.AddLength"
3009: dimension9 = profile3.Dimensions.AddLength(line5)
3010: stepName = "profile3.End"
3011: validation10 = profile3.[End](12)
3012: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3013: stepName = "profile3.Visible"
3014: profile3.Visible = False
3015: stepName = "helpers.BodyVolume"
3016: volume11 = BodyVolume(doc)
3017: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3018: array24 = TypedArray("Profile", New Object() {profile3})
3019: model = doc.Models.AddFiniteExtrudedProtrusion(1, array24, PlaneSide(plane1, 2, 2), 0.01)
3020: stepName = "helpers.CheckFeature"
3021: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3022: stepName = "model.ExtrudedProtrusions.Item"
3023: feature12 = model.ExtrudedProtrusions.Item(1)
3024: stepName = "helpers.EdgeAt"
3025: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
3026: stepName = "helpers.BodyVolume"
3027: volume15 = BodyVolume(doc)
3028: stepName = "model.Chamfers.AddEqualSetback"
3029: array25 = TypedArray("Edge", New Object() {edge13})
3030: chamfer14 = model.Chamfers.AddEqualSetback(1, array25, 0.001)
3031: stepName = "helpers.CheckFeature"
3032: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05b"
3034: stepName = "helpers.BasePlane"
3035: plane1 = BasePlane(doc, "XY")
3036: stepName = "doc.ProfileSets.Add"
3037: ps2 = doc.ProfileSets.Add()
3038: stepName = "ps2.Profiles.Add"
3039: profile3 = ps2.Profiles.Add(plane1)
3040: stepName = "profile3.Lines2d.AddBy2Points"
3041: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3042: stepName = "profile3.Lines2d.AddBy2Points"
3043: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3044: stepName = "profile3.Lines2d.AddBy2Points"
3045: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3046: stepName = "profile3.Lines2d.AddBy2Points"
3047: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3048: stepName = "profile3.Relations2d.AddKeypoint"
3049: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3050: stepName = "profile3.Relations2d.AddKeypoint"
3051: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3052: stepName = "profile3.Relations2d.AddKeypoint"
3053: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3054: stepName = "profile3.Relations2d.AddKeypoint"
3055: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3056: stepName = "profile3.Relations2d.AddFix"
3057: profile3.Relations2d.AddFix(line4)
3058: stepName = "profile3.Relations2d.AddFix"
3059: profile3.Relations2d.AddFix(line6)
3060: stepName = "profile3.Dimensions.Constraint"
3061: profile3.Dimensions.Constraint = False
3062: stepName = "profile3.Dimensions.AddLength"
3063: dimension8 = profile3.Dimensions.AddLength(line4)
3064: stepName = "profile3.Dimensions.AddLength"
3065: dimension9 = profile3.Dimensions.AddLength(line5)
3066: stepName = "profile3.End"
3067: validation10 = profile3.[End](12)
3068: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3069: stepName = "profile3.Visible"
3070: profile3.Visible = False
3071: stepName = "helpers.BodyVolume"
3072: volume11 = BodyVolume(doc)
3073: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3074: array26 = TypedArray("Profile", New Object() {profile3})
3075: model = doc.Models.AddFiniteExtrudedProtrusion(1, array26, PlaneSide(plane1, 2, 2), 0.01)
3076: stepName = "helpers.CheckFeature"
3077: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3078: stepName = "model.ExtrudedProtrusions.Item"
3079: feature12 = model.ExtrudedProtrusions.Item(1)
3080: stepName = "helpers.EdgeAt"
3081: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
3082: stepName = "helpers.BodyVolume"
3083: volume15 = BodyVolume(doc)
3084: stepName = "model.Chamfers.AddEqualSetback"
3085: array27 = TypedArray("Edge", New Object() {edge13})
3086: chamfer14 = model.Chamfers.AddEqualSetback(1, array27, 0.0015)
3087: stepName = "helpers.CheckFeature"
3088: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05c"
3090: stepName = "helpers.BasePlane"
3091: plane1 = BasePlane(doc, "XY")
3092: stepName = "doc.ProfileSets.Add"
3093: ps2 = doc.ProfileSets.Add()
3094: stepName = "ps2.Profiles.Add"
3095: profile3 = ps2.Profiles.Add(plane1)
3096: stepName = "profile3.Lines2d.AddBy2Points"
3097: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3098: stepName = "profile3.Lines2d.AddBy2Points"
3099: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3100: stepName = "profile3.Lines2d.AddBy2Points"
3101: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3102: stepName = "profile3.Lines2d.AddBy2Points"
3103: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3104: stepName = "profile3.Relations2d.AddKeypoint"
3105: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3106: stepName = "profile3.Relations2d.AddKeypoint"
3107: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3108: stepName = "profile3.Relations2d.AddKeypoint"
3109: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3110: stepName = "profile3.Relations2d.AddKeypoint"
3111: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3112: stepName = "profile3.Relations2d.AddFix"
3113: profile3.Relations2d.AddFix(line4)
3114: stepName = "profile3.Relations2d.AddFix"
3115: profile3.Relations2d.AddFix(line6)
3116: stepName = "profile3.Dimensions.Constraint"
3117: profile3.Dimensions.Constraint = False
3118: stepName = "profile3.Dimensions.AddLength"
3119: dimension8 = profile3.Dimensions.AddLength(line4)
3120: stepName = "profile3.Dimensions.AddLength"
3121: dimension9 = profile3.Dimensions.AddLength(line5)
3122: stepName = "profile3.End"
3123: validation10 = profile3.[End](12)
3124: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3125: stepName = "profile3.Visible"
3126: profile3.Visible = False
3127: stepName = "helpers.BodyVolume"
3128: volume11 = BodyVolume(doc)
3129: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3130: array28 = TypedArray("Profile", New Object() {profile3})
3131: model = doc.Models.AddFiniteExtrudedProtrusion(1, array28, PlaneSide(plane1, 2, 2), 0.01)
3132: stepName = "helpers.CheckFeature"
3133: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3134: stepName = "model.ExtrudedProtrusions.Item"
3135: feature12 = model.ExtrudedProtrusions.Item(1)
3136: stepName = "helpers.EdgeAt"
3137: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
3138: stepName = "helpers.ChamferFace"
3139: face14 = ChamferFace(model, edge13, False)
3140: stepName = "helpers.BodyVolume"
3141: volume16 = BodyVolume(doc)
3142: stepName = "model.Chamfers.AddUnequalSetback"
3143: array29 = TypedArray("Edge", New Object() {edge13})
3144: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array29, 0.001, 0.002)
3145: stepName = "helpers.CheckFeature"
3146: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05d"
3148: stepName = "helpers.BasePlane"
3149: plane1 = BasePlane(doc, "XY")
3150: stepName = "doc.ProfileSets.Add"
3151: ps2 = doc.ProfileSets.Add()
3152: stepName = "ps2.Profiles.Add"
3153: profile3 = ps2.Profiles.Add(plane1)
3154: stepName = "profile3.Lines2d.AddBy2Points"
3155: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3156: stepName = "profile3.Lines2d.AddBy2Points"
3157: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3158: stepName = "profile3.Lines2d.AddBy2Points"
3159: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3160: stepName = "profile3.Lines2d.AddBy2Points"
3161: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3162: stepName = "profile3.Relations2d.AddKeypoint"
3163: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3164: stepName = "profile3.Relations2d.AddKeypoint"
3165: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3166: stepName = "profile3.Relations2d.AddKeypoint"
3167: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3168: stepName = "profile3.Relations2d.AddKeypoint"
3169: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3170: stepName = "profile3.Relations2d.AddFix"
3171: profile3.Relations2d.AddFix(line4)
3172: stepName = "profile3.Relations2d.AddFix"
3173: profile3.Relations2d.AddFix(line6)
3174: stepName = "profile3.Dimensions.Constraint"
3175: profile3.Dimensions.Constraint = False
3176: stepName = "profile3.Dimensions.AddLength"
3177: dimension8 = profile3.Dimensions.AddLength(line4)
3178: stepName = "profile3.Dimensions.AddLength"
3179: dimension9 = profile3.Dimensions.AddLength(line5)
3180: stepName = "profile3.End"
3181: validation10 = profile3.[End](12)
3182: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3183: stepName = "profile3.Visible"
3184: profile3.Visible = False
3185: stepName = "helpers.BodyVolume"
3186: volume11 = BodyVolume(doc)
3187: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3188: array30 = TypedArray("Profile", New Object() {profile3})
3189: model = doc.Models.AddFiniteExtrudedProtrusion(1, array30, PlaneSide(plane1, 2, 2), 0.01)
3190: stepName = "helpers.CheckFeature"
3191: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3192: stepName = "model.ExtrudedProtrusions.Item"
3193: feature12 = model.ExtrudedProtrusions.Item(1)
3194: stepName = "helpers.EdgeAt"
3195: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
3196: stepName = "helpers.ChamferFace"
3197: face14 = ChamferFace(model, edge13, True)
3198: stepName = "helpers.BodyVolume"
3199: volume16 = BodyVolume(doc)
3200: stepName = "model.Chamfers.AddUnequalSetback"
3201: array31 = TypedArray("Edge", New Object() {edge13})
3202: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array31, 0.001, 0.002)
3203: stepName = "helpers.CheckFeature"
3204: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05e"
3206: stepName = "helpers.BasePlane"
3207: plane1 = BasePlane(doc, "XY")
3208: stepName = "doc.ProfileSets.Add"
3209: ps2 = doc.ProfileSets.Add()
3210: stepName = "ps2.Profiles.Add"
3211: profile3 = ps2.Profiles.Add(plane1)
3212: stepName = "profile3.Lines2d.AddBy2Points"
3213: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3214: stepName = "profile3.Lines2d.AddBy2Points"
3215: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3216: stepName = "profile3.Lines2d.AddBy2Points"
3217: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3218: stepName = "profile3.Lines2d.AddBy2Points"
3219: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3220: stepName = "profile3.Relations2d.AddKeypoint"
3221: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3222: stepName = "profile3.Relations2d.AddKeypoint"
3223: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3224: stepName = "profile3.Relations2d.AddKeypoint"
3225: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3226: stepName = "profile3.Relations2d.AddKeypoint"
3227: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3228: stepName = "profile3.Relations2d.AddFix"
3229: profile3.Relations2d.AddFix(line4)
3230: stepName = "profile3.Relations2d.AddFix"
3231: profile3.Relations2d.AddFix(line6)
3232: stepName = "profile3.Dimensions.Constraint"
3233: profile3.Dimensions.Constraint = False
3234: stepName = "profile3.Dimensions.AddLength"
3235: dimension8 = profile3.Dimensions.AddLength(line4)
3236: stepName = "profile3.Dimensions.AddLength"
3237: dimension9 = profile3.Dimensions.AddLength(line5)
3238: stepName = "profile3.End"
3239: validation10 = profile3.[End](12)
3240: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3241: stepName = "profile3.Visible"
3242: profile3.Visible = False
3243: stepName = "helpers.BodyVolume"
3244: volume11 = BodyVolume(doc)
3245: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3246: array32 = TypedArray("Profile", New Object() {profile3})
3247: model = doc.Models.AddFiniteExtrudedProtrusion(1, array32, PlaneSide(plane1, 2, 2), 0.01)
3248: stepName = "helpers.CheckFeature"
3249: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3250: stepName = "model.ExtrudedProtrusions.Item"
3251: feature12 = model.ExtrudedProtrusions.Item(1)
3252: stepName = "helpers.EdgeAt"
3253: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
3254: stepName = "helpers.FaceAt"
3255: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
3256: stepName = "helpers.BodyVolume"
3257: volume16 = BodyVolume(doc)
3258: stepName = "model.Chamfers.AddSetbackAngle"
3259: array33 = TypedArray("Edge", New Object() {edge13})
3260: chamfer15 = model.Chamfers.AddSetbackAngle(face14, 1, array33, 0.002, 0.5235987755982988)
3261: stepName = "helpers.CheckFeature"
3262: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P05f"
3264: stepName = "helpers.BasePlane"
3265: plane1 = BasePlane(doc, "XY")
3266: stepName = "doc.ProfileSets.Add"
3267: ps2 = doc.ProfileSets.Add()
3268: stepName = "ps2.Profiles.Add"
3269: profile3 = ps2.Profiles.Add(plane1)
3270: stepName = "profile3.Lines2d.AddBy2Points"
3271: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3272: stepName = "profile3.Lines2d.AddBy2Points"
3273: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3274: stepName = "profile3.Lines2d.AddBy2Points"
3275: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3276: stepName = "profile3.Lines2d.AddBy2Points"
3277: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3278: stepName = "profile3.Relations2d.AddKeypoint"
3279: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3280: stepName = "profile3.Relations2d.AddKeypoint"
3281: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3282: stepName = "profile3.Relations2d.AddKeypoint"
3283: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3284: stepName = "profile3.Relations2d.AddKeypoint"
3285: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3286: stepName = "profile3.Relations2d.AddFix"
3287: profile3.Relations2d.AddFix(line4)
3288: stepName = "profile3.Relations2d.AddFix"
3289: profile3.Relations2d.AddFix(line6)
3290: stepName = "profile3.Dimensions.Constraint"
3291: profile3.Dimensions.Constraint = False
3292: stepName = "profile3.Dimensions.AddLength"
3293: dimension8 = profile3.Dimensions.AddLength(line4)
3294: stepName = "profile3.Dimensions.AddLength"
3295: dimension9 = profile3.Dimensions.AddLength(line5)
3296: stepName = "profile3.End"
3297: validation10 = profile3.[End](12)
3298: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3299: stepName = "profile3.Visible"
3300: profile3.Visible = False
3301: stepName = "helpers.BodyVolume"
3302: volume11 = BodyVolume(doc)
3303: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3304: array34 = TypedArray("Profile", New Object() {profile3})
3305: model = doc.Models.AddFiniteExtrudedProtrusion(1, array34, PlaneSide(plane1, 2, 2), 0.01)
3306: stepName = "helpers.CheckFeature"
3307: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3308: stepName = "model.ExtrudedProtrusions.Item"
3309: feature12 = model.ExtrudedProtrusions.Item(1)
3310: stepName = "helpers.EdgeAt"
3311: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
3312: stepName = "helpers.FaceAt"
3313: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
3314: stepName = "helpers.OtherFace"
3315: face15 = OtherFace(model, edge13, face14)
3316: stepName = "helpers.BodyVolume"
3317: volume17 = BodyVolume(doc)
3318: stepName = "model.Chamfers.AddSetbackAngle"
3319: array35 = TypedArray("Edge", New Object() {edge13})
3320: chamfer16 = model.Chamfers.AddSetbackAngle(face15, 1, array35, 0.002, 0.5235987755982988)
3321: stepName = "helpers.CheckFeature"
3322: CheckFeature(doc, chamfer16, volume17, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P06a"
3324: stepName = "helpers.BasePlane"
3325: plane1 = BasePlane(doc, "XY")
3326: stepName = "doc.ProfileSets.Add"
3327: ps2 = doc.ProfileSets.Add()
3328: stepName = "ps2.Profiles.Add"
3329: profile3 = ps2.Profiles.Add(plane1)
3330: stepName = "profile3.Lines2d.AddBy2Points"
3331: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3332: stepName = "profile3.Lines2d.AddBy2Points"
3333: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3334: stepName = "profile3.Lines2d.AddBy2Points"
3335: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3336: stepName = "profile3.Lines2d.AddBy2Points"
3337: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3338: stepName = "profile3.Relations2d.AddKeypoint"
3339: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3340: stepName = "profile3.Relations2d.AddKeypoint"
3341: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3342: stepName = "profile3.Relations2d.AddKeypoint"
3343: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3344: stepName = "profile3.Relations2d.AddKeypoint"
3345: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3346: stepName = "profile3.Relations2d.AddFix"
3347: profile3.Relations2d.AddFix(line4)
3348: stepName = "profile3.Relations2d.AddFix"
3349: profile3.Relations2d.AddFix(line6)
3350: stepName = "profile3.Dimensions.Constraint"
3351: profile3.Dimensions.Constraint = False
3352: stepName = "profile3.Dimensions.AddLength"
3353: dimension8 = profile3.Dimensions.AddLength(line4)
3354: stepName = "profile3.Dimensions.AddLength"
3355: dimension9 = profile3.Dimensions.AddLength(line5)
3356: stepName = "profile3.End"
3357: validation10 = profile3.[End](12)
3358: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3359: stepName = "profile3.Visible"
3360: profile3.Visible = False
3361: stepName = "helpers.BodyVolume"
3362: volume11 = BodyVolume(doc)
3363: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3364: array36 = TypedArray("Profile", New Object() {profile3})
3365: model = doc.Models.AddFiniteExtrudedProtrusion(1, array36, PlaneSide(plane1, 2, 2), 0.01)
3366: stepName = "helpers.CheckFeature"
3367: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3368: stepName = "model.ExtrudedProtrusions.Item"
3369: feature12 = model.ExtrudedProtrusions.Item(1)
3370: stepName = "helpers.FaceAt"
3371: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
3372: stepName = "helpers.BodyVolume"
3373: volume15 = BodyVolume(doc)
3374: stepName = "model.Thinwalls.Add"
3375: array37 = TypedArray("Face", New Object() {face14})
3376: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.0015, array37)
3377: stepName = "helpers.CheckFeature"
3378: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P06b"
3380: stepName = "helpers.BasePlane"
3381: plane1 = BasePlane(doc, "XY")
3382: stepName = "doc.ProfileSets.Add"
3383: ps2 = doc.ProfileSets.Add()
3384: stepName = "ps2.Profiles.Add"
3385: profile3 = ps2.Profiles.Add(plane1)
3386: stepName = "profile3.Lines2d.AddBy2Points"
3387: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3388: stepName = "profile3.Lines2d.AddBy2Points"
3389: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3390: stepName = "profile3.Lines2d.AddBy2Points"
3391: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3392: stepName = "profile3.Lines2d.AddBy2Points"
3393: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3394: stepName = "profile3.Relations2d.AddKeypoint"
3395: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3396: stepName = "profile3.Relations2d.AddKeypoint"
3397: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3398: stepName = "profile3.Relations2d.AddKeypoint"
3399: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3400: stepName = "profile3.Relations2d.AddKeypoint"
3401: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3402: stepName = "profile3.Relations2d.AddFix"
3403: profile3.Relations2d.AddFix(line4)
3404: stepName = "profile3.Relations2d.AddFix"
3405: profile3.Relations2d.AddFix(line6)
3406: stepName = "profile3.Dimensions.Constraint"
3407: profile3.Dimensions.Constraint = False
3408: stepName = "profile3.Dimensions.AddLength"
3409: dimension8 = profile3.Dimensions.AddLength(line4)
3410: stepName = "profile3.Dimensions.AddLength"
3411: dimension9 = profile3.Dimensions.AddLength(line5)
3412: stepName = "profile3.End"
3413: validation10 = profile3.[End](12)
3414: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3415: stepName = "profile3.Visible"
3416: profile3.Visible = False
3417: stepName = "helpers.BodyVolume"
3418: volume11 = BodyVolume(doc)
3419: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3420: array38 = TypedArray("Profile", New Object() {profile3})
3421: model = doc.Models.AddFiniteExtrudedProtrusion(1, array38, PlaneSide(plane1, 2, 2), 0.01)
3422: stepName = "helpers.CheckFeature"
3423: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3424: stepName = "model.ExtrudedProtrusions.Item"
3425: feature12 = model.ExtrudedProtrusions.Item(1)
3426: stepName = "helpers.FaceAt"
3427: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
3428: stepName = "helpers.BodyVolume"
3429: volume15 = BodyVolume(doc)
3430: stepName = "model.Thinwalls.Add"
3431: array39 = TypedArray("Face", New Object() {face14})
3432: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.002, array39)
3433: stepName = "helpers.CheckFeature"
3434: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P07a"
3436: stepName = "helpers.BasePlane"
3437: plane1 = BasePlane(doc, "XY")
3438: stepName = "doc.ProfileSets.Add"
3439: ps2 = doc.ProfileSets.Add()
3440: stepName = "ps2.Profiles.Add"
3441: profile3 = ps2.Profiles.Add(plane1)
3442: stepName = "profile3.Lines2d.AddBy2Points"
3443: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
3444: stepName = "profile3.Lines2d.AddBy2Points"
3445: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
3446: stepName = "profile3.Lines2d.AddBy2Points"
3447: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
3448: stepName = "profile3.Lines2d.AddBy2Points"
3449: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3450: stepName = "profile3.Relations2d.AddKeypoint"
3451: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3452: stepName = "profile3.Relations2d.AddKeypoint"
3453: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3454: stepName = "profile3.Relations2d.AddKeypoint"
3455: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3456: stepName = "profile3.Relations2d.AddKeypoint"
3457: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3458: stepName = "profile3.Relations2d.AddFix"
3459: profile3.Relations2d.AddFix(line4)
3460: stepName = "profile3.Relations2d.AddFix"
3461: profile3.Relations2d.AddFix(line6)
3462: stepName = "profile3.Dimensions.Constraint"
3463: profile3.Dimensions.Constraint = False
3464: stepName = "profile3.Dimensions.AddLength"
3465: dimension8 = profile3.Dimensions.AddLength(line4)
3466: stepName = "profile3.Dimensions.AddLength"
3467: dimension9 = profile3.Dimensions.AddLength(line5)
3468: stepName = "profile3.End"
3469: validation10 = profile3.[End](12)
3470: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3471: stepName = "profile3.Visible"
3472: profile3.Visible = False
3473: stepName = "helpers.BodyVolume"
3474: volume11 = BodyVolume(doc)
3475: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3476: array40 = TypedArray("Profile", New Object() {profile3})
3477: model = doc.Models.AddFiniteExtrudedProtrusion(1, array40, PlaneSide(plane1, 2, 2), 0.005)
3478: stepName = "helpers.CheckFeature"
3479: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3480: stepName = "model.ExtrudedProtrusions.Item"
3481: feature12 = model.ExtrudedProtrusions.Item(1)
3482: stepName = "helpers.FaceAt"
3483: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
3484: stepName = "doc.RefPlanes.AddParallelByDistance"
3485: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3486: stepName = "doc.ProfileSets.Add"
3487: ps15 = doc.ProfileSets.Add()
3488: stepName = "ps15.Profiles.Add"
3489: profile16 = ps15.Profiles.Add(plane14)
3490: stepName = "profile16.Holes2d.Add"
3491: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
3492: stepName = "profile16.End"
3493: validation18 = profile16.[End](1)
3494: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
3495: stepName = "profile16.Visible"
3496: profile16.Visible = False
3497: stepName = "doc.HoleDataCollection.Add"
3498: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
3499: stepName = "helpers.BodyVolume"
3500: volume21 = BodyVolume(doc)
3501: stepName = "model.Holes.AddThroughAll"
3502: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
3503: stepName = "helpers.CheckFeature"
3504: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
3505: stepName = "helpers.BasePlane"
3506: plane22 = BasePlane(doc, "XY")
3507: stepName = "helpers.BodyVolume"
3508: volume24 = BodyVolume(doc)
3509: stepName = "model.Patterns.AddByRectangular"
3510: array41 = TypedArray("Hole", New Object() {hole20})
3511: pattern23 = model.Patterns.AddByRectangular(1, array41, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
3512: stepName = "helpers.CheckFeature"
3513: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P07b"
3515: stepName = "helpers.BasePlane"
3516: plane1 = BasePlane(doc, "XY")
3517: stepName = "doc.ProfileSets.Add"
3518: ps2 = doc.ProfileSets.Add()
3519: stepName = "ps2.Profiles.Add"
3520: profile3 = ps2.Profiles.Add(plane1)
3521: stepName = "profile3.Lines2d.AddBy2Points"
3522: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
3523: stepName = "profile3.Lines2d.AddBy2Points"
3524: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
3525: stepName = "profile3.Lines2d.AddBy2Points"
3526: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
3527: stepName = "profile3.Lines2d.AddBy2Points"
3528: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3529: stepName = "profile3.Relations2d.AddKeypoint"
3530: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3531: stepName = "profile3.Relations2d.AddKeypoint"
3532: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3533: stepName = "profile3.Relations2d.AddKeypoint"
3534: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3535: stepName = "profile3.Relations2d.AddKeypoint"
3536: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3537: stepName = "profile3.Relations2d.AddFix"
3538: profile3.Relations2d.AddFix(line4)
3539: stepName = "profile3.Relations2d.AddFix"
3540: profile3.Relations2d.AddFix(line6)
3541: stepName = "profile3.Dimensions.Constraint"
3542: profile3.Dimensions.Constraint = False
3543: stepName = "profile3.Dimensions.AddLength"
3544: dimension8 = profile3.Dimensions.AddLength(line4)
3545: stepName = "profile3.Dimensions.AddLength"
3546: dimension9 = profile3.Dimensions.AddLength(line5)
3547: stepName = "profile3.End"
3548: validation10 = profile3.[End](12)
3549: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3550: stepName = "profile3.Visible"
3551: profile3.Visible = False
3552: stepName = "helpers.BodyVolume"
3553: volume11 = BodyVolume(doc)
3554: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3555: array42 = TypedArray("Profile", New Object() {profile3})
3556: model = doc.Models.AddFiniteExtrudedProtrusion(1, array42, PlaneSide(plane1, 2, 2), 0.005)
3557: stepName = "helpers.CheckFeature"
3558: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3559: stepName = "model.ExtrudedProtrusions.Item"
3560: feature12 = model.ExtrudedProtrusions.Item(1)
3561: stepName = "helpers.FaceAt"
3562: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
3563: stepName = "doc.RefPlanes.AddParallelByDistance"
3564: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3565: stepName = "doc.ProfileSets.Add"
3566: ps15 = doc.ProfileSets.Add()
3567: stepName = "ps15.Profiles.Add"
3568: profile16 = ps15.Profiles.Add(plane14)
3569: stepName = "profile16.Holes2d.Add"
3570: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
3571: stepName = "profile16.End"
3572: validation18 = profile16.[End](1)
3573: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
3574: stepName = "profile16.Visible"
3575: profile16.Visible = False
3576: stepName = "doc.HoleDataCollection.Add"
3577: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
3578: stepName = "helpers.BodyVolume"
3579: volume21 = BodyVolume(doc)
3580: stepName = "model.Holes.AddThroughAll"
3581: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
3582: stepName = "helpers.CheckFeature"
3583: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
3584: stepName = "helpers.BasePlane"
3585: plane22 = BasePlane(doc, "XY")
3586: stepName = "helpers.BodyVolume"
3587: volume24 = BodyVolume(doc)
3588: stepName = "model.Patterns.AddByRectangular"
3589: array43 = TypedArray("Hole", New Object() {hole20})
3590: pattern23 = model.Patterns.AddByRectangular(1, array43, plane22, 4, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
3591: stepName = "helpers.CheckFeature"
3592: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P08a"
3594: stepName = "helpers.BasePlane"
3595: plane1 = BasePlane(doc, "XY")
3596: stepName = "doc.ProfileSets.Add"
3597: ps2 = doc.ProfileSets.Add()
3598: stepName = "ps2.Profiles.Add"
3599: profile3 = ps2.Profiles.Add(plane1)
3600: stepName = "profile3.Circles2d.AddByCenterRadius"
3601: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
3602: stepName = "profile3.Relations2d.AddFix"
3603: profile3.Relations2d.AddFix(circle4)
3604: stepName = "profile3.Dimensions.Constraint"
3605: profile3.Dimensions.Constraint = False
3606: stepName = "profile3.Dimensions.AddCircularDiameter"
3607: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
3608: stepName = "profile3.End"
3609: validation6 = profile3.[End](12)
3610: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
3611: stepName = "profile3.Visible"
3612: profile3.Visible = False
3613: stepName = "helpers.BodyVolume"
3614: volume7 = BodyVolume(doc)
3615: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3616: array44 = TypedArray("Profile", New Object() {profile3})
3617: model = doc.Models.AddFiniteExtrudedProtrusion(1, array44, PlaneSide(plane1, 2, 2), 0.005)
3618: stepName = "helpers.CheckFeature"
3619: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3620: stepName = "model.ExtrudedProtrusions.Item"
3621: feature8 = model.ExtrudedProtrusions.Item(1)
3622: stepName = "helpers.FaceAt"
3623: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
3624: stepName = "doc.RefPlanes.AddParallelByDistance"
3625: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3626: stepName = "doc.ProfileSets.Add"
3627: ps11 = doc.ProfileSets.Add()
3628: stepName = "ps11.Profiles.Add"
3629: profile12 = ps11.Profiles.Add(plane10)
3630: stepName = "profile12.Holes2d.Add"
3631: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
3632: stepName = "profile12.End"
3633: validation14 = profile12.[End](1)
3634: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
3635: stepName = "profile12.Visible"
3636: profile12.Visible = False
3637: stepName = "doc.HoleDataCollection.Add"
3638: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
3639: stepName = "helpers.BodyVolume"
3640: volume17 = BodyVolume(doc)
3641: stepName = "model.Holes.AddThroughAll"
3642: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
3643: stepName = "helpers.CheckFeature"
3644: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
3645: stepName = "helpers.BasePlane"
3646: plane18 = BasePlane(doc, "XY")
3647: stepName = "helpers.BodyVolume"
3648: volume20 = BodyVolume(doc)
3649: stepName = "model.Patterns.AddByCircular"
3650: array45 = TypedArray("Hole", New Object() {hole16})
3651: array46 = TypedArray("Double", New Object() {0, 0, 0})
3652: pattern19 = model.Patterns.AddByCircular(1, array45, plane18, 6, 1.0471975511965976, array46, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
3653: stepName = "helpers.CheckFeature"
3654: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P08b"
3656: stepName = "helpers.BasePlane"
3657: plane1 = BasePlane(doc, "XY")
3658: stepName = "doc.ProfileSets.Add"
3659: ps2 = doc.ProfileSets.Add()
3660: stepName = "ps2.Profiles.Add"
3661: profile3 = ps2.Profiles.Add(plane1)
3662: stepName = "profile3.Circles2d.AddByCenterRadius"
3663: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
3664: stepName = "profile3.Relations2d.AddFix"
3665: profile3.Relations2d.AddFix(circle4)
3666: stepName = "profile3.Dimensions.Constraint"
3667: profile3.Dimensions.Constraint = False
3668: stepName = "profile3.Dimensions.AddCircularDiameter"
3669: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
3670: stepName = "profile3.End"
3671: validation6 = profile3.[End](12)
3672: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
3673: stepName = "profile3.Visible"
3674: profile3.Visible = False
3675: stepName = "helpers.BodyVolume"
3676: volume7 = BodyVolume(doc)
3677: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3678: array47 = TypedArray("Profile", New Object() {profile3})
3679: model = doc.Models.AddFiniteExtrudedProtrusion(1, array47, PlaneSide(plane1, 2, 2), 0.005)
3680: stepName = "helpers.CheckFeature"
3681: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3682: stepName = "model.ExtrudedProtrusions.Item"
3683: feature8 = model.ExtrudedProtrusions.Item(1)
3684: stepName = "helpers.FaceAt"
3685: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
3686: stepName = "doc.RefPlanes.AddParallelByDistance"
3687: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3688: stepName = "doc.ProfileSets.Add"
3689: ps11 = doc.ProfileSets.Add()
3690: stepName = "ps11.Profiles.Add"
3691: profile12 = ps11.Profiles.Add(plane10)
3692: stepName = "profile12.Holes2d.Add"
3693: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
3694: stepName = "profile12.End"
3695: validation14 = profile12.[End](1)
3696: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
3697: stepName = "profile12.Visible"
3698: profile12.Visible = False
3699: stepName = "doc.HoleDataCollection.Add"
3700: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
3701: stepName = "helpers.BodyVolume"
3702: volume17 = BodyVolume(doc)
3703: stepName = "model.Holes.AddThroughAll"
3704: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
3705: stepName = "helpers.CheckFeature"
3706: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
3707: stepName = "helpers.BasePlane"
3708: plane18 = BasePlane(doc, "XY")
3709: stepName = "helpers.BodyVolume"
3710: volume20 = BodyVolume(doc)
3711: stepName = "model.Patterns.AddByCircular"
3712: array48 = TypedArray("Hole", New Object() {hole16})
3713: array49 = TypedArray("Double", New Object() {0, 0, 0})
3714: pattern19 = model.Patterns.AddByCircular(1, array48, plane18, 8, 0.7853981633974483, array49, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
3715: stepName = "helpers.CheckFeature"
3716: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P09a"
3718: stepName = "helpers.BasePlane"
3719: plane1 = BasePlane(doc, "XY")
3720: stepName = "doc.ProfileSets.Add"
3721: ps2 = doc.ProfileSets.Add()
3722: stepName = "ps2.Profiles.Add"
3723: profile3 = ps2.Profiles.Add(plane1)
3724: stepName = "profile3.Lines2d.AddBy2Points"
3725: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3726: stepName = "profile3.Lines2d.AddBy2Points"
3727: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3728: stepName = "profile3.Lines2d.AddBy2Points"
3729: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3730: stepName = "profile3.Lines2d.AddBy2Points"
3731: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3732: stepName = "profile3.Relations2d.AddKeypoint"
3733: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3734: stepName = "profile3.Relations2d.AddKeypoint"
3735: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3736: stepName = "profile3.Relations2d.AddKeypoint"
3737: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3738: stepName = "profile3.Relations2d.AddKeypoint"
3739: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3740: stepName = "profile3.Relations2d.AddFix"
3741: profile3.Relations2d.AddFix(line4)
3742: stepName = "profile3.Relations2d.AddFix"
3743: profile3.Relations2d.AddFix(line6)
3744: stepName = "profile3.Dimensions.Constraint"
3745: profile3.Dimensions.Constraint = False
3746: stepName = "profile3.Dimensions.AddLength"
3747: dimension8 = profile3.Dimensions.AddLength(line4)
3748: stepName = "profile3.Dimensions.AddLength"
3749: dimension9 = profile3.Dimensions.AddLength(line5)
3750: stepName = "profile3.End"
3751: validation10 = profile3.[End](12)
3752: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3753: stepName = "profile3.Visible"
3754: profile3.Visible = False
3755: stepName = "helpers.BodyVolume"
3756: volume11 = BodyVolume(doc)
3757: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3758: array50 = TypedArray("Profile", New Object() {profile3})
3759: model = doc.Models.AddFiniteExtrudedProtrusion(1, array50, PlaneSide(plane1, 2, 2), 0.01)
3760: stepName = "helpers.CheckFeature"
3761: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3762: stepName = "model.ExtrudedProtrusions.Item"
3763: feature12 = model.ExtrudedProtrusions.Item(1)
3764: stepName = "helpers.FaceAt"
3765: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
3766: stepName = "doc.RefPlanes.AddParallelByDistance"
3767: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3768: stepName = "doc.ProfileSets.Add"
3769: ps15 = doc.ProfileSets.Add()
3770: stepName = "ps15.Profiles.Add"
3771: profile16 = ps15.Profiles.Add(plane14)
3772: stepName = "profile16.Lines2d.AddBy2Points"
3773: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
3774: stepName = "profile16.Lines2d.AddBy2Points"
3775: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
3776: stepName = "profile16.Lines2d.AddBy2Points"
3777: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
3778: stepName = "profile16.Lines2d.AddBy2Points"
3779: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
3780: stepName = "profile16.Relations2d.AddKeypoint"
3781: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
3782: stepName = "profile16.Relations2d.AddKeypoint"
3783: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
3784: stepName = "profile16.Relations2d.AddKeypoint"
3785: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
3786: stepName = "profile16.Relations2d.AddKeypoint"
3787: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
3788: stepName = "profile16.Relations2d.AddFix"
3789: profile16.Relations2d.AddFix(line17)
3790: stepName = "profile16.Relations2d.AddFix"
3791: profile16.Relations2d.AddFix(line19)
3792: stepName = "profile16.Dimensions.Constraint"
3793: profile16.Dimensions.Constraint = False
3794: stepName = "profile16.Dimensions.AddLength"
3795: dimension21 = profile16.Dimensions.AddLength(line17)
3796: stepName = "profile16.Dimensions.AddLength"
3797: dimension22 = profile16.Dimensions.AddLength(line18)
3798: stepName = "profile16.End"
3799: validation23 = profile16.[End](1)
3800: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
3801: stepName = "profile16.Visible"
3802: profile16.Visible = False
3803: stepName = "helpers.BodyVolume"
3804: volume25 = BodyVolume(doc)
3805: stepName = "model.ExtrudedProtrusions.AddFinite"
3806: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
3807: stepName = "helpers.CheckFeature"
3808: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
3809: stepName = "helpers.BasePlane"
3810: plane26 = BasePlane(doc, "XZ")
3811: stepName = "helpers.BodyVolume"
3812: volume28 = BodyVolume(doc)
3813: stepName = "model.MirrorCopies.Add"
3814: array51 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
3815: mirror27 = model.MirrorCopies.Add(plane26, 1, array51)
3816: stepName = "helpers.CheckFeature"
3817: CheckFeature(doc, mirror27, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P09b"
3819: stepName = "helpers.BasePlane"
3820: plane1 = BasePlane(doc, "XY")
3821: stepName = "doc.ProfileSets.Add"
3822: ps2 = doc.ProfileSets.Add()
3823: stepName = "ps2.Profiles.Add"
3824: profile3 = ps2.Profiles.Add(plane1)
3825: stepName = "profile3.Lines2d.AddBy2Points"
3826: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3827: stepName = "profile3.Lines2d.AddBy2Points"
3828: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3829: stepName = "profile3.Lines2d.AddBy2Points"
3830: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3831: stepName = "profile3.Lines2d.AddBy2Points"
3832: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3833: stepName = "profile3.Relations2d.AddKeypoint"
3834: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3835: stepName = "profile3.Relations2d.AddKeypoint"
3836: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3837: stepName = "profile3.Relations2d.AddKeypoint"
3838: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3839: stepName = "profile3.Relations2d.AddKeypoint"
3840: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3841: stepName = "profile3.Relations2d.AddFix"
3842: profile3.Relations2d.AddFix(line4)
3843: stepName = "profile3.Relations2d.AddFix"
3844: profile3.Relations2d.AddFix(line6)
3845: stepName = "profile3.Dimensions.Constraint"
3846: profile3.Dimensions.Constraint = False
3847: stepName = "profile3.Dimensions.AddLength"
3848: dimension8 = profile3.Dimensions.AddLength(line4)
3849: stepName = "profile3.Dimensions.AddLength"
3850: dimension9 = profile3.Dimensions.AddLength(line5)
3851: stepName = "profile3.End"
3852: validation10 = profile3.[End](12)
3853: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3854: stepName = "profile3.Visible"
3855: profile3.Visible = False
3856: stepName = "helpers.BodyVolume"
3857: volume11 = BodyVolume(doc)
3858: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3859: array52 = TypedArray("Profile", New Object() {profile3})
3860: model = doc.Models.AddFiniteExtrudedProtrusion(1, array52, PlaneSide(plane1, 2, 2), 0.01)
3861: stepName = "helpers.CheckFeature"
3862: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3863: stepName = "model.ExtrudedProtrusions.Item"
3864: feature12 = model.ExtrudedProtrusions.Item(1)
3865: stepName = "helpers.FaceAt"
3866: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
3867: stepName = "doc.RefPlanes.AddParallelByDistance"
3868: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3869: stepName = "doc.ProfileSets.Add"
3870: ps15 = doc.ProfileSets.Add()
3871: stepName = "ps15.Profiles.Add"
3872: profile16 = ps15.Profiles.Add(plane14)
3873: stepName = "profile16.Lines2d.AddBy2Points"
3874: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1))
3875: stepName = "profile16.Lines2d.AddBy2Points"
3876: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1))
3877: stepName = "profile16.Lines2d.AddBy2Points"
3878: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1))
3879: stepName = "profile16.Lines2d.AddBy2Points"
3880: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1))
3881: stepName = "profile16.Relations2d.AddKeypoint"
3882: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
3883: stepName = "profile16.Relations2d.AddKeypoint"
3884: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
3885: stepName = "profile16.Relations2d.AddKeypoint"
3886: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
3887: stepName = "profile16.Relations2d.AddKeypoint"
3888: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
3889: stepName = "profile16.Relations2d.AddFix"
3890: profile16.Relations2d.AddFix(line17)
3891: stepName = "profile16.Relations2d.AddFix"
3892: profile16.Relations2d.AddFix(line19)
3893: stepName = "profile16.Dimensions.Constraint"
3894: profile16.Dimensions.Constraint = False
3895: stepName = "profile16.Dimensions.AddLength"
3896: dimension21 = profile16.Dimensions.AddLength(line17)
3897: stepName = "profile16.Dimensions.AddLength"
3898: dimension22 = profile16.Dimensions.AddLength(line18)
3899: stepName = "profile16.End"
3900: validation23 = profile16.[End](1)
3901: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
3902: stepName = "profile16.Visible"
3903: profile16.Visible = False
3904: stepName = "helpers.BodyVolume"
3905: volume25 = BodyVolume(doc)
3906: stepName = "model.ExtrudedProtrusions.AddFinite"
3907: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
3908: stepName = "helpers.CheckFeature"
3909: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
3910: stepName = "helpers.BasePlane"
3911: plane26 = BasePlane(doc, "XZ")
3912: stepName = "helpers.BodyVolume"
3913: volume28 = BodyVolume(doc)
3914: stepName = "model.MirrorCopies.Add"
3915: array53 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
3916: mirror27 = model.MirrorCopies.Add(plane26, 1, array53)
3917: stepName = "helpers.CheckFeature"
3918: CheckFeature(doc, mirror27, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P10a"
3920: stepName = "helpers.BasePlane"
3921: plane1 = BasePlane(doc, "XY")
3922: stepName = "doc.ProfileSets.Add"
3923: ps2 = doc.ProfileSets.Add()
3924: stepName = "ps2.Profiles.Add"
3925: profile3 = ps2.Profiles.Add(plane1)
3926: stepName = "profile3.Lines2d.AddBy2Points"
3927: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
3928: stepName = "profile3.Dimensions.Constraint"
3929: profile3.Dimensions.Constraint = False
3930: stepName = "profile3.Dimensions.AddLength"
3931: dimension5 = profile3.Dimensions.AddLength(line4)
3932: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
3933: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
3934: stepName = "profile3.Dimensions.Constraint"
3935: profile3.Dimensions.Constraint = False
3936: stepName = "profile3.Dimensions.AddCircularDiameter"
3937: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
3938: stepName = "profile3.Lines2d.AddBy2Points"
3939: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
3940: stepName = "profile3.Dimensions.Constraint"
3941: profile3.Dimensions.Constraint = False
3942: stepName = "profile3.Dimensions.AddLength"
3943: dimension9 = profile3.Dimensions.AddLength(line8)
3944: stepName = "profile3.Relations2d.AddKeypoint"
3945: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
3946: stepName = "profile3.Relations2d.AddKeypoint"
3947: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
3948: stepName = "profile3.Relations2d.AddFix"
3949: profile3.Relations2d.AddFix(line4)
3950: stepName = "profile3.End"
3951: validation10 = profile3.[End](12)
3952: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3953: stepName = "profile3.Visible"
3954: profile3.Visible = False
3955: stepName = "helpers.BasePlane"
3956: plane11 = BasePlane(doc, "YZ")
3957: stepName = "doc.ProfileSets.Add"
3958: ps12 = doc.ProfileSets.Add()
3959: stepName = "ps12.Profiles.Add"
3960: profile13 = ps12.Profiles.Add(plane11)
3961: stepName = "profile13.Circles2d.AddByCenterRadius"
3962: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.002)
3963: stepName = "profile13.Relations2d.AddFix"
3964: profile13.Relations2d.AddFix(circle14)
3965: stepName = "profile13.Dimensions.Constraint"
3966: profile13.Dimensions.Constraint = False
3967: stepName = "profile13.Dimensions.AddCircularDiameter"
3968: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
3969: stepName = "profile13.End"
3970: validation16 = profile13.[End](1)
3971: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
3972: stepName = "profile13.Visible"
3973: profile13.Visible = False
3974: stepName = "helpers.BodyVolume"
3975: volume17 = BodyVolume(doc)
3976: stepName = "doc.Models.AddSweptProtrusion"
3977: array54 = TypedArray("Profile", New Object() {profile3})
3978: array55 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
3979: array56 = TypedArray("Profile", New Object() {profile13})
3980: array57 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
3981: array58 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
3982: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array54, array55, 1, array56, array57, array58, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
3983: stepName = "helpers.CheckFeature"
3984: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
3985: stepName = "model.SweptProtrusions.Item"
3986: feature18 = model.SweptProtrusions.Item(1)
            Case "P10b"
3988: stepName = "helpers.BasePlane"
3989: plane1 = BasePlane(doc, "XY")
3990: stepName = "doc.ProfileSets.Add"
3991: ps2 = doc.ProfileSets.Add()
3992: stepName = "ps2.Profiles.Add"
3993: profile3 = ps2.Profiles.Add(plane1)
3994: stepName = "profile3.Lines2d.AddBy2Points"
3995: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
3996: stepName = "profile3.Dimensions.Constraint"
3997: profile3.Dimensions.Constraint = False
3998: stepName = "profile3.Dimensions.AddLength"
3999: dimension5 = profile3.Dimensions.AddLength(line4)
4000: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
4001: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
4002: stepName = "profile3.Dimensions.Constraint"
4003: profile3.Dimensions.Constraint = False
4004: stepName = "profile3.Dimensions.AddCircularDiameter"
4005: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
4006: stepName = "profile3.Lines2d.AddBy2Points"
4007: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
4008: stepName = "profile3.Dimensions.Constraint"
4009: profile3.Dimensions.Constraint = False
4010: stepName = "profile3.Dimensions.AddLength"
4011: dimension9 = profile3.Dimensions.AddLength(line8)
4012: stepName = "profile3.Relations2d.AddKeypoint"
4013: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
4014: stepName = "profile3.Relations2d.AddKeypoint"
4015: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
4016: stepName = "profile3.Relations2d.AddFix"
4017: profile3.Relations2d.AddFix(line4)
4018: stepName = "profile3.End"
4019: validation10 = profile3.[End](12)
4020: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4021: stepName = "profile3.Visible"
4022: profile3.Visible = False
4023: stepName = "helpers.BasePlane"
4024: plane11 = BasePlane(doc, "YZ")
4025: stepName = "doc.ProfileSets.Add"
4026: ps12 = doc.ProfileSets.Add()
4027: stepName = "ps12.Profiles.Add"
4028: profile13 = ps12.Profiles.Add(plane11)
4029: stepName = "profile13.Circles2d.AddByCenterRadius"
4030: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.0025)
4031: stepName = "profile13.Relations2d.AddFix"
4032: profile13.Relations2d.AddFix(circle14)
4033: stepName = "profile13.Dimensions.Constraint"
4034: profile13.Dimensions.Constraint = False
4035: stepName = "profile13.Dimensions.AddCircularDiameter"
4036: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
4037: stepName = "profile13.End"
4038: validation16 = profile13.[End](1)
4039: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
4040: stepName = "profile13.Visible"
4041: profile13.Visible = False
4042: stepName = "helpers.BodyVolume"
4043: volume17 = BodyVolume(doc)
4044: stepName = "doc.Models.AddSweptProtrusion"
4045: array59 = TypedArray("Profile", New Object() {profile3})
4046: array60 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
4047: array61 = TypedArray("Profile", New Object() {profile13})
4048: array62 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
4049: array63 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
4050: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array59, array60, 1, array61, array62, array63, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
4051: stepName = "helpers.CheckFeature"
4052: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
4053: stepName = "model.SweptProtrusions.Item"
4054: feature18 = model.SweptProtrusions.Item(1)
            Case "P11a"
4056: stepName = "helpers.BasePlane"
4057: plane1 = BasePlane(doc, "XY")
4058: stepName = "doc.ProfileSets.Add"
4059: ps2 = doc.ProfileSets.Add()
4060: stepName = "ps2.Profiles.Add"
4061: profile3 = ps2.Profiles.Add(plane1)
4062: stepName = "profile3.Lines2d.AddBy2Points"
4063: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
4064: stepName = "profile3.Lines2d.AddBy2Points"
4065: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
4066: stepName = "profile3.Lines2d.AddBy2Points"
4067: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
4068: stepName = "profile3.Lines2d.AddBy2Points"
4069: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
4070: stepName = "profile3.Relations2d.AddKeypoint"
4071: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4072: stepName = "profile3.Relations2d.AddKeypoint"
4073: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4074: stepName = "profile3.Relations2d.AddKeypoint"
4075: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4076: stepName = "profile3.Relations2d.AddKeypoint"
4077: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4078: stepName = "profile3.Relations2d.AddFix"
4079: profile3.Relations2d.AddFix(line4)
4080: stepName = "profile3.Relations2d.AddFix"
4081: profile3.Relations2d.AddFix(line6)
4082: stepName = "profile3.Dimensions.Constraint"
4083: profile3.Dimensions.Constraint = False
4084: stepName = "profile3.Dimensions.AddLength"
4085: dimension8 = profile3.Dimensions.AddLength(line4)
4086: stepName = "profile3.Dimensions.AddLength"
4087: dimension9 = profile3.Dimensions.AddLength(line5)
4088: stepName = "profile3.End"
4089: validation10 = profile3.[End](1)
4090: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4091: stepName = "profile3.Visible"
4092: profile3.Visible = False
4093: stepName = "helpers.BasePlane"
4094: plane11 = BasePlane(doc, "XY")
4095: stepName = "doc.RefPlanes.AddParallelByDistance"
4096: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 2, 2))
4097: stepName = "doc.ProfileSets.Add"
4098: ps13 = doc.ProfileSets.Add()
4099: stepName = "ps13.Profiles.Add"
4100: profile14 = ps13.Profiles.Add(plane12)
4101: stepName = "profile14.Circles2d.AddByCenterRadius"
4102: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.03, 0), Coordinate(profile14, 0.0, 0.0, 0.03, 1), 0.005)
4103: stepName = "profile14.Relations2d.AddFix"
4104: profile14.Relations2d.AddFix(circle15)
4105: stepName = "profile14.Dimensions.Constraint"
4106: profile14.Dimensions.Constraint = False
4107: stepName = "profile14.Dimensions.AddCircularDiameter"
4108: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
4109: stepName = "profile14.End"
4110: validation17 = profile14.[End](1)
4111: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
4112: stepName = "profile14.Visible"
4113: profile14.Visible = False
4114: stepName = "helpers.ValidateLoftSections"
4115: array64 = TypedArray("Profile", New Object() {profile3, profile14})
4116: array65 = TypedArray("Object", New Object() {plane1, plane12})
4117: ValidateLoftSections(array64, array65)
4118: stepName = "helpers.BodyVolume"
4119: volume18 = BodyVolume(doc)
4120: stepName = "doc.Models.AddLoftedProtrusion"
4121: array66 = TypedArray("Profile", New Object() {profile3, profile14})
4122: array67 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
4123: array68 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1)}), TypedArray("Double", New Object() {0, 0})})
4124: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array66, array67, array68, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
4125: stepName = "helpers.CheckFeature"
4126: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
4127: stepName = "model.LoftedProtrusions.Item"
4128: feature19 = model.LoftedProtrusions.Item(1)
            Case "P11b"
4130: stepName = "helpers.BasePlane"
4131: plane1 = BasePlane(doc, "XY")
4132: stepName = "doc.ProfileSets.Add"
4133: ps2 = doc.ProfileSets.Add()
4134: stepName = "ps2.Profiles.Add"
4135: profile3 = ps2.Profiles.Add(plane1)
4136: stepName = "profile3.Lines2d.AddBy2Points"
4137: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
4138: stepName = "profile3.Lines2d.AddBy2Points"
4139: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
4140: stepName = "profile3.Lines2d.AddBy2Points"
4141: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
4142: stepName = "profile3.Lines2d.AddBy2Points"
4143: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
4144: stepName = "profile3.Relations2d.AddKeypoint"
4145: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4146: stepName = "profile3.Relations2d.AddKeypoint"
4147: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4148: stepName = "profile3.Relations2d.AddKeypoint"
4149: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4150: stepName = "profile3.Relations2d.AddKeypoint"
4151: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4152: stepName = "profile3.Relations2d.AddFix"
4153: profile3.Relations2d.AddFix(line4)
4154: stepName = "profile3.Relations2d.AddFix"
4155: profile3.Relations2d.AddFix(line6)
4156: stepName = "profile3.Dimensions.Constraint"
4157: profile3.Dimensions.Constraint = False
4158: stepName = "profile3.Dimensions.AddLength"
4159: dimension8 = profile3.Dimensions.AddLength(line4)
4160: stepName = "profile3.Dimensions.AddLength"
4161: dimension9 = profile3.Dimensions.AddLength(line5)
4162: stepName = "profile3.End"
4163: validation10 = profile3.[End](1)
4164: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4165: stepName = "profile3.Visible"
4166: profile3.Visible = False
4167: stepName = "helpers.BasePlane"
4168: plane11 = BasePlane(doc, "XY")
4169: stepName = "doc.RefPlanes.AddParallelByDistance"
4170: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.04, PlaneSide(plane11, 2, 2))
4171: stepName = "doc.ProfileSets.Add"
4172: ps13 = doc.ProfileSets.Add()
4173: stepName = "ps13.Profiles.Add"
4174: profile14 = ps13.Profiles.Add(plane12)
4175: stepName = "profile14.Circles2d.AddByCenterRadius"
4176: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.04, 0), Coordinate(profile14, 0.0, 0.0, 0.04, 1), 0.005)
4177: stepName = "profile14.Relations2d.AddFix"
4178: profile14.Relations2d.AddFix(circle15)
4179: stepName = "profile14.Dimensions.Constraint"
4180: profile14.Dimensions.Constraint = False
4181: stepName = "profile14.Dimensions.AddCircularDiameter"
4182: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
4183: stepName = "profile14.End"
4184: validation17 = profile14.[End](1)
4185: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
4186: stepName = "profile14.Visible"
4187: profile14.Visible = False
4188: stepName = "helpers.ValidateLoftSections"
4189: array69 = TypedArray("Profile", New Object() {profile3, profile14})
4190: array70 = TypedArray("Object", New Object() {plane1, plane12})
4191: ValidateLoftSections(array69, array70)
4192: stepName = "helpers.BodyVolume"
4193: volume18 = BodyVolume(doc)
4194: stepName = "doc.Models.AddLoftedProtrusion"
4195: array71 = TypedArray("Profile", New Object() {profile3, profile14})
4196: array72 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
4197: array73 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1)}), TypedArray("Double", New Object() {0, 0})})
4198: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array71, array72, array73, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
4199: stepName = "helpers.CheckFeature"
4200: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
4201: stepName = "model.LoftedProtrusions.Item"
4202: feature19 = model.LoftedProtrusions.Item(1)
            Case "P12a"
4204: stepName = "helpers.ParametricPlate"
4205: model = ParametricPlate(doc, "plate_w", 20, 30, 10, "plate_w/2")
4206: stepName = "helpers.CheckFeature"
4207: CheckFeature(doc, model, 0.0, "add", "parametric plate", True)
            Case "P12b"
4209: stepName = "helpers.ParametricPlate"
4210: model = ParametricPlate(doc, "plate_w", 25, 30, 12.5, "plate_w/2")
4211: stepName = "helpers.CheckFeature"
4212: CheckFeature(doc, model, 0.0, "add", "parametric plate", True)
            Case "P13a"
4214: stepName = "helpers.BasePlane"
4215: plane1 = BasePlane(doc, "XY")
4216: stepName = "doc.RefPlanes.AddParallelByDistance"
4217: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.015, PlaneSide(plane1, 2, 2))
4218: stepName = "doc.ProfileSets.Add"
4219: ps3 = doc.ProfileSets.Add()
4220: stepName = "ps3.Profiles.Add"
4221: profile4 = ps3.Profiles.Add(plane2)
4222: stepName = "profile4.Circles2d.AddByCenterRadius"
4223: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.015, 0), Coordinate(profile4, 0.0, 0.0, 0.015, 1), 0.005)
4224: stepName = "profile4.Relations2d.AddFix"
4225: profile4.Relations2d.AddFix(circle5)
4226: stepName = "profile4.Dimensions.Constraint"
4227: profile4.Dimensions.Constraint = False
4228: stepName = "profile4.Dimensions.AddCircularDiameter"
4229: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
4230: stepName = "profile4.End"
4231: validation7 = profile4.[End](12)
4232: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
4233: stepName = "profile4.Visible"
4234: profile4.Visible = False
4235: stepName = "helpers.BodyVolume"
4236: volume8 = BodyVolume(doc)
4237: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4238: array74 = TypedArray("Profile", New Object() {profile4})
4239: model = doc.Models.AddFiniteExtrudedProtrusion(1, array74, PlaneSide(plane2, 2, 2), 0.005)
4240: stepName = "helpers.CheckFeature"
4241: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4242: stepName = "model.ExtrudedProtrusions.Item"
4243: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P13b"
4245: stepName = "helpers.BasePlane"
4246: plane1 = BasePlane(doc, "XY")
4247: stepName = "doc.RefPlanes.AddParallelByDistance"
4248: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.02, PlaneSide(plane1, 2, 2))
4249: stepName = "doc.ProfileSets.Add"
4250: ps3 = doc.ProfileSets.Add()
4251: stepName = "ps3.Profiles.Add"
4252: profile4 = ps3.Profiles.Add(plane2)
4253: stepName = "profile4.Circles2d.AddByCenterRadius"
4254: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.02, 0), Coordinate(profile4, 0.0, 0.0, 0.02, 1), 0.005)
4255: stepName = "profile4.Relations2d.AddFix"
4256: profile4.Relations2d.AddFix(circle5)
4257: stepName = "profile4.Dimensions.Constraint"
4258: profile4.Dimensions.Constraint = False
4259: stepName = "profile4.Dimensions.AddCircularDiameter"
4260: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
4261: stepName = "profile4.End"
4262: validation7 = profile4.[End](12)
4263: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
4264: stepName = "profile4.Visible"
4265: profile4.Visible = False
4266: stepName = "helpers.BodyVolume"
4267: volume8 = BodyVolume(doc)
4268: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4269: array75 = TypedArray("Profile", New Object() {profile4})
4270: model = doc.Models.AddFiniteExtrudedProtrusion(1, array75, PlaneSide(plane2, 2, 2), 0.005)
4271: stepName = "helpers.CheckFeature"
4272: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4273: stepName = "model.ExtrudedProtrusions.Item"
4274: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P14a"
4276: stepName = "helpers.Path3D"
4277: array76 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 0.02, 0.0, 0.0, 0.02, 0.02, 0.01})
4278: path1 = Path3D(doc, array76)
4279: stepName = "helpers.BasePlane"
4280: plane2 = BasePlane(doc, "YZ")
4281: stepName = "doc.ProfileSets.Add"
4282: ps3 = doc.ProfileSets.Add()
4283: stepName = "ps3.Profiles.Add"
4284: profile4 = ps3.Profiles.Add(plane2)
4285: stepName = "profile4.Circles2d.AddByCenterRadius"
4286: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.0, 0), Coordinate(profile4, 0.0, 0.0, 0.0, 1), 0.0015)
4287: stepName = "profile4.Relations2d.AddFix"
4288: profile4.Relations2d.AddFix(circle5)
4289: stepName = "profile4.Dimensions.Constraint"
4290: profile4.Dimensions.Constraint = False
4291: stepName = "profile4.Dimensions.AddCircularDiameter"
4292: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
4293: stepName = "profile4.End"
4294: validation7 = profile4.[End](1)
4295: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
4296: stepName = "profile4.Visible"
4297: profile4.Visible = False
4298: stepName = "helpers.BodyVolume"
4299: volume8 = BodyVolume(doc)
4300: stepName = "helpers.Sweep3D"
4301: model = Sweep3D(doc, path1, profile4)
4302: stepName = "helpers.CheckFeature"
4303: CheckFeature(doc, model, volume8, "add", "doc.Models.AddSweptProtrusion", True)
4304: stepName = "model.SweptProtrusions.Item"
4305: feature9 = model.SweptProtrusions.Item(1)
            Case "P14b"
4307: stepName = "helpers.Path3D"
4308: array77 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 0.02, 0.0, 0.0, 0.02, 0.02, 0.015})
4309: path1 = Path3D(doc, array77)
4310: stepName = "helpers.BasePlane"
4311: plane2 = BasePlane(doc, "YZ")
4312: stepName = "doc.ProfileSets.Add"
4313: ps3 = doc.ProfileSets.Add()
4314: stepName = "ps3.Profiles.Add"
4315: profile4 = ps3.Profiles.Add(plane2)
4316: stepName = "profile4.Circles2d.AddByCenterRadius"
4317: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.0, 0), Coordinate(profile4, 0.0, 0.0, 0.0, 1), 0.0015)
4318: stepName = "profile4.Relations2d.AddFix"
4319: profile4.Relations2d.AddFix(circle5)
4320: stepName = "profile4.Dimensions.Constraint"
4321: profile4.Dimensions.Constraint = False
4322: stepName = "profile4.Dimensions.AddCircularDiameter"
4323: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
4324: stepName = "profile4.End"
4325: validation7 = profile4.[End](1)
4326: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
4327: stepName = "profile4.Visible"
4328: profile4.Visible = False
4329: stepName = "helpers.BodyVolume"
4330: volume8 = BodyVolume(doc)
4331: stepName = "helpers.Sweep3D"
4332: model = Sweep3D(doc, path1, profile4)
4333: stepName = "helpers.CheckFeature"
4334: CheckFeature(doc, model, volume8, "add", "doc.Models.AddSweptProtrusion", True)
4335: stepName = "model.SweptProtrusions.Item"
4336: feature9 = model.SweptProtrusions.Item(1)
            Case "P15a"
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
4378: array78 = TypedArray("Profile", New Object() {profile3})
4379: model = doc.Models.AddFiniteExtrudedProtrusion(1, array78, PlaneSide(plane1, 2, 2), 0.01)
4380: stepName = "helpers.CheckFeature"
4381: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4382: stepName = "model.ExtrudedProtrusions.Item"
4383: feature12 = model.ExtrudedProtrusions.Item(1)
4384: stepName = "helpers.ApplyAppearance"
4385: ApplyAppearance(doc, model, "red", "model")
            Case "P15b"
4387: stepName = "helpers.BasePlane"
4388: plane1 = BasePlane(doc, "XY")
4389: stepName = "doc.ProfileSets.Add"
4390: ps2 = doc.ProfileSets.Add()
4391: stepName = "ps2.Profiles.Add"
4392: profile3 = ps2.Profiles.Add(plane1)
4393: stepName = "profile3.Lines2d.AddBy2Points"
4394: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4395: stepName = "profile3.Lines2d.AddBy2Points"
4396: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4397: stepName = "profile3.Lines2d.AddBy2Points"
4398: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4399: stepName = "profile3.Lines2d.AddBy2Points"
4400: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4401: stepName = "profile3.Relations2d.AddKeypoint"
4402: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4403: stepName = "profile3.Relations2d.AddKeypoint"
4404: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4405: stepName = "profile3.Relations2d.AddKeypoint"
4406: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4407: stepName = "profile3.Relations2d.AddKeypoint"
4408: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4409: stepName = "profile3.Relations2d.AddFix"
4410: profile3.Relations2d.AddFix(line4)
4411: stepName = "profile3.Relations2d.AddFix"
4412: profile3.Relations2d.AddFix(line6)
4413: stepName = "profile3.Dimensions.Constraint"
4414: profile3.Dimensions.Constraint = False
4415: stepName = "profile3.Dimensions.AddLength"
4416: dimension8 = profile3.Dimensions.AddLength(line4)
4417: stepName = "profile3.Dimensions.AddLength"
4418: dimension9 = profile3.Dimensions.AddLength(line5)
4419: stepName = "profile3.End"
4420: validation10 = profile3.[End](12)
4421: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4422: stepName = "profile3.Visible"
4423: profile3.Visible = False
4424: stepName = "helpers.BodyVolume"
4425: volume11 = BodyVolume(doc)
4426: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4427: array79 = TypedArray("Profile", New Object() {profile3})
4428: model = doc.Models.AddFiniteExtrudedProtrusion(1, array79, PlaneSide(plane1, 2, 2), 0.01)
4429: stepName = "helpers.CheckFeature"
4430: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4431: stepName = "model.ExtrudedProtrusions.Item"
4432: feature12 = model.ExtrudedProtrusions.Item(1)
4433: stepName = "helpers.ApplyAppearance"
4434: ApplyAppearance(doc, model, "red", "model")
4435: stepName = "helpers.ApplyAppearance"
4436: ApplyAppearance(doc, model, "red", "model")
4437: stepName = "helpers.FaceAt"
4438: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
4439: stepName = "helpers.ApplyAppearance"
4440: ApplyAppearance(doc, face13, "blue", "face")
            Case "P16a"
4442: stepName = "helpers.BasePlane"
4443: plane1 = BasePlane(doc, "XY")
4444: stepName = "doc.ProfileSets.Add"
4445: ps2 = doc.ProfileSets.Add()
4446: stepName = "ps2.Profiles.Add"
4447: profile3 = ps2.Profiles.Add(plane1)
4448: stepName = "profile3.Circles2d.AddByCenterRadius"
4449: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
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
4464: array80 = TypedArray("Profile", New Object() {profile3})
4465: model = doc.Models.AddFiniteExtrudedProtrusion(1, array80, PlaneSide(plane1, 2, 2), 0.02)
4466: stepName = "helpers.CheckFeature"
4467: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4468: stepName = "model.ExtrudedProtrusions.Item"
4469: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "S01a"
4471: stepName = "helpers.BasePlane"
4472: plane1 = BasePlane(doc, "XY")
4473: stepName = "doc.ProfileSets.Add"
4474: ps2 = doc.ProfileSets.Add()
4475: stepName = "ps2.Profiles.Add"
4476: profile3 = ps2.Profiles.Add(plane1)
4477: stepName = "profile3.Lines2d.AddBy2Points"
4478: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4479: stepName = "profile3.Lines2d.AddBy2Points"
4480: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4481: stepName = "profile3.Lines2d.AddBy2Points"
4482: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4483: stepName = "profile3.Lines2d.AddBy2Points"
4484: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4485: stepName = "profile3.Relations2d.AddKeypoint"
4486: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4487: stepName = "profile3.Relations2d.AddKeypoint"
4488: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4489: stepName = "profile3.Relations2d.AddKeypoint"
4490: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4491: stepName = "profile3.Relations2d.AddKeypoint"
4492: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4493: stepName = "profile3.Relations2d.AddFix"
4494: profile3.Relations2d.AddFix(line4)
4495: stepName = "profile3.Relations2d.AddFix"
4496: profile3.Relations2d.AddFix(line6)
4497: stepName = "profile3.Dimensions.Constraint"
4498: profile3.Dimensions.Constraint = False
4499: stepName = "profile3.Dimensions.AddLength"
4500: dimension8 = profile3.Dimensions.AddLength(line4)
4501: stepName = "profile3.Dimensions.AddLength"
4502: dimension9 = profile3.Dimensions.AddLength(line5)
4503: stepName = "profile3.End"
4504: validation10 = profile3.[End](12)
4505: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4506: stepName = "profile3.Visible"
4507: profile3.Visible = False
4508: stepName = "doc.SetGlobalParameter"
4509: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4510: stepName = "doc.SetGlobalParameter"
4511: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4512: stepName = "doc.SetGlobalParameter"
4513: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4514: stepName = "helpers.BodyVolume"
4515: volume11 = BodyVolume(doc)
4516: stepName = "doc.Models.AddBaseTab"
4517: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4518: stepName = "helpers.CheckFeature"
4519: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
            Case "S01b"
4521: stepName = "helpers.BasePlane"
4522: plane1 = BasePlane(doc, "XY")
4523: stepName = "doc.ProfileSets.Add"
4524: ps2 = doc.ProfileSets.Add()
4525: stepName = "ps2.Profiles.Add"
4526: profile3 = ps2.Profiles.Add(plane1)
4527: stepName = "profile3.Lines2d.AddBy2Points"
4528: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4529: stepName = "profile3.Lines2d.AddBy2Points"
4530: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4531: stepName = "profile3.Lines2d.AddBy2Points"
4532: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4533: stepName = "profile3.Lines2d.AddBy2Points"
4534: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4535: stepName = "profile3.Relations2d.AddKeypoint"
4536: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4537: stepName = "profile3.Relations2d.AddKeypoint"
4538: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4539: stepName = "profile3.Relations2d.AddKeypoint"
4540: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4541: stepName = "profile3.Relations2d.AddKeypoint"
4542: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4543: stepName = "profile3.Relations2d.AddFix"
4544: profile3.Relations2d.AddFix(line4)
4545: stepName = "profile3.Relations2d.AddFix"
4546: profile3.Relations2d.AddFix(line6)
4547: stepName = "profile3.Dimensions.Constraint"
4548: profile3.Dimensions.Constraint = False
4549: stepName = "profile3.Dimensions.AddLength"
4550: dimension8 = profile3.Dimensions.AddLength(line4)
4551: stepName = "profile3.Dimensions.AddLength"
4552: dimension9 = profile3.Dimensions.AddLength(line5)
4553: stepName = "profile3.End"
4554: validation10 = profile3.[End](12)
4555: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4556: stepName = "profile3.Visible"
4557: profile3.Visible = False
4558: stepName = "doc.SetGlobalParameter"
4559: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.0025)
4560: stepName = "doc.SetGlobalParameter"
4561: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4562: stepName = "doc.SetGlobalParameter"
4563: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4564: stepName = "helpers.BodyVolume"
4565: volume11 = BodyVolume(doc)
4566: stepName = "doc.Models.AddBaseTab"
4567: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4568: stepName = "helpers.CheckFeature"
4569: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
            Case "S02a"
4571: stepName = "helpers.BasePlane"
4572: plane1 = BasePlane(doc, "XY")
4573: stepName = "doc.ProfileSets.Add"
4574: ps2 = doc.ProfileSets.Add()
4575: stepName = "ps2.Profiles.Add"
4576: profile3 = ps2.Profiles.Add(plane1)
4577: stepName = "profile3.Lines2d.AddBy2Points"
4578: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4579: stepName = "profile3.Lines2d.AddBy2Points"
4580: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4581: stepName = "profile3.Lines2d.AddBy2Points"
4582: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4583: stepName = "profile3.Lines2d.AddBy2Points"
4584: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4585: stepName = "profile3.Relations2d.AddKeypoint"
4586: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4587: stepName = "profile3.Relations2d.AddKeypoint"
4588: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4589: stepName = "profile3.Relations2d.AddKeypoint"
4590: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4591: stepName = "profile3.Relations2d.AddKeypoint"
4592: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4593: stepName = "profile3.Relations2d.AddFix"
4594: profile3.Relations2d.AddFix(line4)
4595: stepName = "profile3.Relations2d.AddFix"
4596: profile3.Relations2d.AddFix(line6)
4597: stepName = "profile3.Dimensions.Constraint"
4598: profile3.Dimensions.Constraint = False
4599: stepName = "profile3.Dimensions.AddLength"
4600: dimension8 = profile3.Dimensions.AddLength(line4)
4601: stepName = "profile3.Dimensions.AddLength"
4602: dimension9 = profile3.Dimensions.AddLength(line5)
4603: stepName = "profile3.End"
4604: validation10 = profile3.[End](12)
4605: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4606: stepName = "profile3.Visible"
4607: profile3.Visible = False
4608: stepName = "doc.SetGlobalParameter"
4609: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4610: stepName = "doc.SetGlobalParameter"
4611: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4612: stepName = "doc.SetGlobalParameter"
4613: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4614: stepName = "helpers.BodyVolume"
4615: volume11 = BodyVolume(doc)
4616: stepName = "doc.Models.AddBaseTab"
4617: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4618: stepName = "helpers.CheckFeature"
4619: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4620: stepName = "helpers.EdgeAt"
4621: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4622: stepName = "helpers.FlangeDiagnostic"
4623: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4624: stepName = "helpers.BodyVolume"
4625: volume15 = BodyVolume(doc)
4626: stepName = "model.MultiEdgeFlanges.Add"
4627: array81 = TypedArray("Object", New Object() {edge12})
4628: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array81, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4629: stepName = "helpers.CheckFeature"
4630: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02b"
4632: stepName = "helpers.BasePlane"
4633: plane1 = BasePlane(doc, "XY")
4634: stepName = "doc.ProfileSets.Add"
4635: ps2 = doc.ProfileSets.Add()
4636: stepName = "ps2.Profiles.Add"
4637: profile3 = ps2.Profiles.Add(plane1)
4638: stepName = "profile3.Lines2d.AddBy2Points"
4639: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4640: stepName = "profile3.Lines2d.AddBy2Points"
4641: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4642: stepName = "profile3.Lines2d.AddBy2Points"
4643: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4644: stepName = "profile3.Lines2d.AddBy2Points"
4645: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4646: stepName = "profile3.Relations2d.AddKeypoint"
4647: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4648: stepName = "profile3.Relations2d.AddKeypoint"
4649: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4650: stepName = "profile3.Relations2d.AddKeypoint"
4651: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4652: stepName = "profile3.Relations2d.AddKeypoint"
4653: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4654: stepName = "profile3.Relations2d.AddFix"
4655: profile3.Relations2d.AddFix(line4)
4656: stepName = "profile3.Relations2d.AddFix"
4657: profile3.Relations2d.AddFix(line6)
4658: stepName = "profile3.Dimensions.Constraint"
4659: profile3.Dimensions.Constraint = False
4660: stepName = "profile3.Dimensions.AddLength"
4661: dimension8 = profile3.Dimensions.AddLength(line4)
4662: stepName = "profile3.Dimensions.AddLength"
4663: dimension9 = profile3.Dimensions.AddLength(line5)
4664: stepName = "profile3.End"
4665: validation10 = profile3.[End](12)
4666: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4667: stepName = "profile3.Visible"
4668: profile3.Visible = False
4669: stepName = "doc.SetGlobalParameter"
4670: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4671: stepName = "doc.SetGlobalParameter"
4672: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4673: stepName = "doc.SetGlobalParameter"
4674: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4675: stepName = "helpers.BodyVolume"
4676: volume11 = BodyVolume(doc)
4677: stepName = "doc.Models.AddBaseTab"
4678: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4679: stepName = "helpers.CheckFeature"
4680: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4681: stepName = "helpers.EdgeAt"
4682: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4683: stepName = "helpers.FlangeDiagnostic"
4684: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.025, 0.001, 0.44, 1.5707963267948966)
4685: stepName = "helpers.BodyVolume"
4686: volume15 = BodyVolume(doc)
4687: stepName = "model.MultiEdgeFlanges.Add"
4688: array82 = TypedArray("Object", New Object() {edge12})
4689: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array82, 2, 0.025, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4690: stepName = "helpers.CheckFeature"
4691: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02c"
4693: stepName = "helpers.BasePlane"
4694: plane1 = BasePlane(doc, "XY")
4695: stepName = "doc.ProfileSets.Add"
4696: ps2 = doc.ProfileSets.Add()
4697: stepName = "ps2.Profiles.Add"
4698: profile3 = ps2.Profiles.Add(plane1)
4699: stepName = "profile3.Lines2d.AddBy2Points"
4700: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4701: stepName = "profile3.Lines2d.AddBy2Points"
4702: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4703: stepName = "profile3.Lines2d.AddBy2Points"
4704: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4705: stepName = "profile3.Lines2d.AddBy2Points"
4706: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4707: stepName = "profile3.Relations2d.AddKeypoint"
4708: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4709: stepName = "profile3.Relations2d.AddKeypoint"
4710: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4711: stepName = "profile3.Relations2d.AddKeypoint"
4712: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4713: stepName = "profile3.Relations2d.AddKeypoint"
4714: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4715: stepName = "profile3.Relations2d.AddFix"
4716: profile3.Relations2d.AddFix(line4)
4717: stepName = "profile3.Relations2d.AddFix"
4718: profile3.Relations2d.AddFix(line6)
4719: stepName = "profile3.Dimensions.Constraint"
4720: profile3.Dimensions.Constraint = False
4721: stepName = "profile3.Dimensions.AddLength"
4722: dimension8 = profile3.Dimensions.AddLength(line4)
4723: stepName = "profile3.Dimensions.AddLength"
4724: dimension9 = profile3.Dimensions.AddLength(line5)
4725: stepName = "profile3.End"
4726: validation10 = profile3.[End](12)
4727: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4728: stepName = "profile3.Visible"
4729: profile3.Visible = False
4730: stepName = "doc.SetGlobalParameter"
4731: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4732: stepName = "doc.SetGlobalParameter"
4733: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4734: stepName = "doc.SetGlobalParameter"
4735: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4736: stepName = "helpers.BodyVolume"
4737: volume11 = BodyVolume(doc)
4738: stepName = "doc.Models.AddBaseTab"
4739: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4740: stepName = "helpers.CheckFeature"
4741: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4742: stepName = "helpers.EdgeAt"
4743: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4744: stepName = "helpers.FlangeDiagnostic"
4745: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.0471975511965976)
4746: stepName = "helpers.BodyVolume"
4747: volume15 = BodyVolume(doc)
4748: stepName = "model.MultiEdgeFlanges.Add"
4749: array83 = TypedArray("Object", New Object() {edge12})
4750: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array83, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.0471975511965976, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4751: stepName = "helpers.CheckFeature"
4752: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02d"
4754: stepName = "helpers.BasePlane"
4755: plane1 = BasePlane(doc, "XY")
4756: stepName = "doc.ProfileSets.Add"
4757: ps2 = doc.ProfileSets.Add()
4758: stepName = "ps2.Profiles.Add"
4759: profile3 = ps2.Profiles.Add(plane1)
4760: stepName = "profile3.Lines2d.AddBy2Points"
4761: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4762: stepName = "profile3.Lines2d.AddBy2Points"
4763: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4764: stepName = "profile3.Lines2d.AddBy2Points"
4765: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4766: stepName = "profile3.Lines2d.AddBy2Points"
4767: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4768: stepName = "profile3.Relations2d.AddKeypoint"
4769: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4770: stepName = "profile3.Relations2d.AddKeypoint"
4771: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4772: stepName = "profile3.Relations2d.AddKeypoint"
4773: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4774: stepName = "profile3.Relations2d.AddKeypoint"
4775: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4776: stepName = "profile3.Relations2d.AddFix"
4777: profile3.Relations2d.AddFix(line4)
4778: stepName = "profile3.Relations2d.AddFix"
4779: profile3.Relations2d.AddFix(line6)
4780: stepName = "profile3.Dimensions.Constraint"
4781: profile3.Dimensions.Constraint = False
4782: stepName = "profile3.Dimensions.AddLength"
4783: dimension8 = profile3.Dimensions.AddLength(line4)
4784: stepName = "profile3.Dimensions.AddLength"
4785: dimension9 = profile3.Dimensions.AddLength(line5)
4786: stepName = "profile3.End"
4787: validation10 = profile3.[End](12)
4788: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4789: stepName = "profile3.Visible"
4790: profile3.Visible = False
4791: stepName = "doc.SetGlobalParameter"
4792: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4793: stepName = "doc.SetGlobalParameter"
4794: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4795: stepName = "doc.SetGlobalParameter"
4796: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4797: stepName = "helpers.BodyVolume"
4798: volume11 = BodyVolume(doc)
4799: stepName = "doc.Models.AddBaseTab"
4800: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4801: stepName = "helpers.CheckFeature"
4802: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4803: stepName = "helpers.EdgeAt"
4804: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4805: stepName = "helpers.FlangeDiagnostic"
4806: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4807: stepName = "helpers.BodyVolume"
4808: volume15 = BodyVolume(doc)
4809: stepName = "model.MultiEdgeFlanges.Add"
4810: array84 = TypedArray("Object", New Object() {edge12})
4811: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array84, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igInsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4812: stepName = "helpers.CheckFeature"
4813: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02e"
4815: stepName = "helpers.BasePlane"
4816: plane1 = BasePlane(doc, "XY")
4817: stepName = "doc.ProfileSets.Add"
4818: ps2 = doc.ProfileSets.Add()
4819: stepName = "ps2.Profiles.Add"
4820: profile3 = ps2.Profiles.Add(plane1)
4821: stepName = "profile3.Lines2d.AddBy2Points"
4822: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4823: stepName = "profile3.Lines2d.AddBy2Points"
4824: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4825: stepName = "profile3.Lines2d.AddBy2Points"
4826: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4827: stepName = "profile3.Lines2d.AddBy2Points"
4828: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4829: stepName = "profile3.Relations2d.AddKeypoint"
4830: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4831: stepName = "profile3.Relations2d.AddKeypoint"
4832: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4833: stepName = "profile3.Relations2d.AddKeypoint"
4834: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4835: stepName = "profile3.Relations2d.AddKeypoint"
4836: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4837: stepName = "profile3.Relations2d.AddFix"
4838: profile3.Relations2d.AddFix(line4)
4839: stepName = "profile3.Relations2d.AddFix"
4840: profile3.Relations2d.AddFix(line6)
4841: stepName = "profile3.Dimensions.Constraint"
4842: profile3.Dimensions.Constraint = False
4843: stepName = "profile3.Dimensions.AddLength"
4844: dimension8 = profile3.Dimensions.AddLength(line4)
4845: stepName = "profile3.Dimensions.AddLength"
4846: dimension9 = profile3.Dimensions.AddLength(line5)
4847: stepName = "profile3.End"
4848: validation10 = profile3.[End](12)
4849: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4850: stepName = "profile3.Visible"
4851: profile3.Visible = False
4852: stepName = "doc.SetGlobalParameter"
4853: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4854: stepName = "doc.SetGlobalParameter"
4855: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4856: stepName = "doc.SetGlobalParameter"
4857: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4858: stepName = "helpers.BodyVolume"
4859: volume11 = BodyVolume(doc)
4860: stepName = "doc.Models.AddBaseTab"
4861: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4862: stepName = "helpers.CheckFeature"
4863: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4864: stepName = "helpers.EdgeAt"
4865: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4866: stepName = "helpers.FlangeDiagnostic"
4867: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4868: stepName = "helpers.BodyVolume"
4869: volume15 = BodyVolume(doc)
4870: stepName = "model.MultiEdgeFlanges.Add"
4871: array85 = TypedArray("Object", New Object() {edge12})
4872: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array85, 2, 0.02, ApiConstant("FeaturePropertyConstants", "igOutside"), System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4873: stepName = "helpers.CheckFeature"
4874: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02f"
4876: stepName = "helpers.BasePlane"
4877: plane1 = BasePlane(doc, "XY")
4878: stepName = "doc.ProfileSets.Add"
4879: ps2 = doc.ProfileSets.Add()
4880: stepName = "ps2.Profiles.Add"
4881: profile3 = ps2.Profiles.Add(plane1)
4882: stepName = "profile3.Lines2d.AddBy2Points"
4883: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4884: stepName = "profile3.Lines2d.AddBy2Points"
4885: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4886: stepName = "profile3.Lines2d.AddBy2Points"
4887: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4888: stepName = "profile3.Lines2d.AddBy2Points"
4889: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4890: stepName = "profile3.Relations2d.AddKeypoint"
4891: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4892: stepName = "profile3.Relations2d.AddKeypoint"
4893: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4894: stepName = "profile3.Relations2d.AddKeypoint"
4895: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4896: stepName = "profile3.Relations2d.AddKeypoint"
4897: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4898: stepName = "profile3.Relations2d.AddFix"
4899: profile3.Relations2d.AddFix(line4)
4900: stepName = "profile3.Relations2d.AddFix"
4901: profile3.Relations2d.AddFix(line6)
4902: stepName = "profile3.Dimensions.Constraint"
4903: profile3.Dimensions.Constraint = False
4904: stepName = "profile3.Dimensions.AddLength"
4905: dimension8 = profile3.Dimensions.AddLength(line4)
4906: stepName = "profile3.Dimensions.AddLength"
4907: dimension9 = profile3.Dimensions.AddLength(line5)
4908: stepName = "profile3.End"
4909: validation10 = profile3.[End](12)
4910: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4911: stepName = "profile3.Visible"
4912: profile3.Visible = False
4913: stepName = "doc.SetGlobalParameter"
4914: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4915: stepName = "doc.SetGlobalParameter"
4916: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4917: stepName = "doc.SetGlobalParameter"
4918: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4919: stepName = "helpers.BodyVolume"
4920: volume11 = BodyVolume(doc)
4921: stepName = "doc.Models.AddBaseTab"
4922: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4923: stepName = "helpers.CheckFeature"
4924: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4925: stepName = "helpers.EdgeAt"
4926: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4927: stepName = "helpers.FlangeExtent"
4928: extent13 = FlangeExtent(edge12, "width")
4929: stepName = "helpers.FlangeWidth1"
4930: width114 = FlangeWidth1(edge12, "width", 0.02, 0.05)
4931: stepName = "helpers.FlangeWidth2"
4932: width215 = FlangeWidth2(edge12, "width", 0.02, 0.05)
4933: stepName = "helpers.FlangeDiagnostic"
4934: diagnostic16 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4935: stepName = "helpers.BodyVolume"
4936: volume18 = BodyVolume(doc)
4937: stepName = "model.MultiEdgeFlanges.Add"
4938: array86 = TypedArray("Object", New Object() {edge12})
4939: flange17 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array86, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, extent13, width114, width215, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4940: stepName = "helpers.CheckFeature"
4941: CheckFeature(doc, flange17, volume18, "add", "model.MultiEdgeFlanges.Add", False)
4942: stepName = "helpers.PartialFlange"
4943: PartialFlange(doc, model, 0.02, 0.05, -1.0)
            Case "S02g"
4945: stepName = "helpers.BasePlane"
4946: plane1 = BasePlane(doc, "XY")
4947: stepName = "doc.ProfileSets.Add"
4948: ps2 = doc.ProfileSets.Add()
4949: stepName = "ps2.Profiles.Add"
4950: profile3 = ps2.Profiles.Add(plane1)
4951: stepName = "profile3.Lines2d.AddBy2Points"
4952: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4953: stepName = "profile3.Lines2d.AddBy2Points"
4954: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4955: stepName = "profile3.Lines2d.AddBy2Points"
4956: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4957: stepName = "profile3.Lines2d.AddBy2Points"
4958: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4959: stepName = "profile3.Relations2d.AddKeypoint"
4960: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4961: stepName = "profile3.Relations2d.AddKeypoint"
4962: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4963: stepName = "profile3.Relations2d.AddKeypoint"
4964: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4965: stepName = "profile3.Relations2d.AddKeypoint"
4966: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4967: stepName = "profile3.Relations2d.AddFix"
4968: profile3.Relations2d.AddFix(line4)
4969: stepName = "profile3.Relations2d.AddFix"
4970: profile3.Relations2d.AddFix(line6)
4971: stepName = "profile3.Dimensions.Constraint"
4972: profile3.Dimensions.Constraint = False
4973: stepName = "profile3.Dimensions.AddLength"
4974: dimension8 = profile3.Dimensions.AddLength(line4)
4975: stepName = "profile3.Dimensions.AddLength"
4976: dimension9 = profile3.Dimensions.AddLength(line5)
4977: stepName = "profile3.End"
4978: validation10 = profile3.[End](12)
4979: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4980: stepName = "profile3.Visible"
4981: profile3.Visible = False
4982: stepName = "doc.SetGlobalParameter"
4983: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4984: stepName = "doc.SetGlobalParameter"
4985: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4986: stepName = "doc.SetGlobalParameter"
4987: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4988: stepName = "helpers.BodyVolume"
4989: volume11 = BodyVolume(doc)
4990: stepName = "doc.Models.AddBaseTab"
4991: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4992: stepName = "helpers.CheckFeature"
4993: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4994: stepName = "helpers.EdgeAt"
4995: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4996: stepName = "helpers.FlangeExtent"
4997: extent13 = FlangeExtent(edge12, "offset")
4998: stepName = "helpers.FlangeWidth1"
4999: width114 = FlangeWidth1(edge12, "offset", 0.01, 0.03)
5000: stepName = "helpers.FlangeWidth2"
5001: width215 = FlangeWidth2(edge12, "offset", 0.01, 0.03)
5002: stepName = "helpers.FlangeDiagnostic"
5003: diagnostic16 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5004: stepName = "helpers.BodyVolume"
5005: volume18 = BodyVolume(doc)
5006: stepName = "model.MultiEdgeFlanges.Add"
5007: array87 = TypedArray("Object", New Object() {edge12})
5008: flange17 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array87, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, extent13, width114, width215, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5009: stepName = "helpers.CheckFeature"
5010: CheckFeature(doc, flange17, volume18, "add", "model.MultiEdgeFlanges.Add", False)
5011: stepName = "helpers.PartialFlange"
5012: PartialFlange(doc, model, 0.01, -1.0, 0.03)
            Case "S02h"
5014: stepName = "helpers.BasePlane"
5015: plane1 = BasePlane(doc, "XY")
5016: stepName = "doc.ProfileSets.Add"
5017: ps2 = doc.ProfileSets.Add()
5018: stepName = "ps2.Profiles.Add"
5019: profile3 = ps2.Profiles.Add(plane1)
5020: stepName = "profile3.Lines2d.AddBy2Points"
5021: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5022: stepName = "profile3.Lines2d.AddBy2Points"
5023: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5024: stepName = "profile3.Lines2d.AddBy2Points"
5025: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5026: stepName = "profile3.Lines2d.AddBy2Points"
5027: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5028: stepName = "profile3.Relations2d.AddKeypoint"
5029: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5030: stepName = "profile3.Relations2d.AddKeypoint"
5031: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5032: stepName = "profile3.Relations2d.AddKeypoint"
5033: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5034: stepName = "profile3.Relations2d.AddKeypoint"
5035: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5036: stepName = "profile3.Relations2d.AddFix"
5037: profile3.Relations2d.AddFix(line4)
5038: stepName = "profile3.Relations2d.AddFix"
5039: profile3.Relations2d.AddFix(line6)
5040: stepName = "profile3.Dimensions.Constraint"
5041: profile3.Dimensions.Constraint = False
5042: stepName = "profile3.Dimensions.AddLength"
5043: dimension8 = profile3.Dimensions.AddLength(line4)
5044: stepName = "profile3.Dimensions.AddLength"
5045: dimension9 = profile3.Dimensions.AddLength(line5)
5046: stepName = "profile3.End"
5047: validation10 = profile3.[End](12)
5048: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5049: stepName = "profile3.Visible"
5050: profile3.Visible = False
5051: stepName = "doc.SetGlobalParameter"
5052: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5053: stepName = "doc.SetGlobalParameter"
5054: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5055: stepName = "doc.SetGlobalParameter"
5056: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5057: stepName = "helpers.BodyVolume"
5058: volume11 = BodyVolume(doc)
5059: stepName = "doc.Models.AddBaseTab"
5060: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5061: stepName = "helpers.CheckFeature"
5062: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5063: stepName = "helpers.EdgeAt"
5064: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5065: stepName = "helpers.FlangeDiagnostic"
5066: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5067: stepName = "helpers.BodyVolume"
5068: volume15 = BodyVolume(doc)
5069: stepName = "model.MultiEdgeFlanges.Add"
5070: array88 = TypedArray("Object", New Object() {edge12})
5071: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array88, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5072: stepName = "helpers.CheckFeature"
5073: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5074: stepName = "helpers.FlangeRelief"
5075: FlangeRelief(flange14, "default", -1.0, 0.001)
            Case "S03a"
5077: stepName = "helpers.BasePlane"
5078: plane1 = BasePlane(doc, "XY")
5079: stepName = "doc.ProfileSets.Add"
5080: ps2 = doc.ProfileSets.Add()
5081: stepName = "ps2.Profiles.Add"
5082: profile3 = ps2.Profiles.Add(plane1)
5083: stepName = "profile3.Lines2d.AddBy2Points"
5084: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5085: stepName = "profile3.Lines2d.AddBy2Points"
5086: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5087: stepName = "profile3.Lines2d.AddBy2Points"
5088: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5089: stepName = "profile3.Lines2d.AddBy2Points"
5090: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5091: stepName = "profile3.Relations2d.AddKeypoint"
5092: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5093: stepName = "profile3.Relations2d.AddKeypoint"
5094: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5095: stepName = "profile3.Relations2d.AddKeypoint"
5096: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5097: stepName = "profile3.Relations2d.AddKeypoint"
5098: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5099: stepName = "profile3.Relations2d.AddFix"
5100: profile3.Relations2d.AddFix(line4)
5101: stepName = "profile3.Relations2d.AddFix"
5102: profile3.Relations2d.AddFix(line6)
5103: stepName = "profile3.Dimensions.Constraint"
5104: profile3.Dimensions.Constraint = False
5105: stepName = "profile3.Dimensions.AddLength"
5106: dimension8 = profile3.Dimensions.AddLength(line4)
5107: stepName = "profile3.Dimensions.AddLength"
5108: dimension9 = profile3.Dimensions.AddLength(line5)
5109: stepName = "profile3.End"
5110: validation10 = profile3.[End](12)
5111: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5112: stepName = "profile3.Visible"
5113: profile3.Visible = False
5114: stepName = "doc.SetGlobalParameter"
5115: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5116: stepName = "doc.SetGlobalParameter"
5117: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5118: stepName = "doc.SetGlobalParameter"
5119: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5120: stepName = "helpers.BodyVolume"
5121: volume11 = BodyVolume(doc)
5122: stepName = "doc.Models.AddBaseTab"
5123: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5124: stepName = "helpers.CheckFeature"
5125: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5126: stepName = "helpers.BodyVolume"
5127: volume12 = BodyVolume(doc)
5128: stepName = "helpers.MultiFlange"
5129: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
5130: stepName = "helpers.CheckFeature"
5131: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03b"
5133: stepName = "helpers.BasePlane"
5134: plane1 = BasePlane(doc, "XY")
5135: stepName = "doc.ProfileSets.Add"
5136: ps2 = doc.ProfileSets.Add()
5137: stepName = "ps2.Profiles.Add"
5138: profile3 = ps2.Profiles.Add(plane1)
5139: stepName = "profile3.Lines2d.AddBy2Points"
5140: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5141: stepName = "profile3.Lines2d.AddBy2Points"
5142: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5143: stepName = "profile3.Lines2d.AddBy2Points"
5144: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5145: stepName = "profile3.Lines2d.AddBy2Points"
5146: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5147: stepName = "profile3.Relations2d.AddKeypoint"
5148: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5149: stepName = "profile3.Relations2d.AddKeypoint"
5150: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5151: stepName = "profile3.Relations2d.AddKeypoint"
5152: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5153: stepName = "profile3.Relations2d.AddKeypoint"
5154: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5155: stepName = "profile3.Relations2d.AddFix"
5156: profile3.Relations2d.AddFix(line4)
5157: stepName = "profile3.Relations2d.AddFix"
5158: profile3.Relations2d.AddFix(line6)
5159: stepName = "profile3.Dimensions.Constraint"
5160: profile3.Dimensions.Constraint = False
5161: stepName = "profile3.Dimensions.AddLength"
5162: dimension8 = profile3.Dimensions.AddLength(line4)
5163: stepName = "profile3.Dimensions.AddLength"
5164: dimension9 = profile3.Dimensions.AddLength(line5)
5165: stepName = "profile3.End"
5166: validation10 = profile3.[End](12)
5167: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5168: stepName = "profile3.Visible"
5169: profile3.Visible = False
5170: stepName = "doc.SetGlobalParameter"
5171: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5172: stepName = "doc.SetGlobalParameter"
5173: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5174: stepName = "doc.SetGlobalParameter"
5175: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5176: stepName = "helpers.BodyVolume"
5177: volume11 = BodyVolume(doc)
5178: stepName = "doc.Models.AddBaseTab"
5179: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5180: stepName = "helpers.CheckFeature"
5181: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5182: stepName = "helpers.BodyVolume"
5183: volume12 = BodyVolume(doc)
5184: stepName = "helpers.MultiFlange"
5185: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""square"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
5186: stepName = "helpers.CheckFeature"
5187: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03c"
5189: stepName = "helpers.BasePlane"
5190: plane1 = BasePlane(doc, "XY")
5191: stepName = "doc.ProfileSets.Add"
5192: ps2 = doc.ProfileSets.Add()
5193: stepName = "ps2.Profiles.Add"
5194: profile3 = ps2.Profiles.Add(plane1)
5195: stepName = "profile3.Lines2d.AddBy2Points"
5196: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5197: stepName = "profile3.Lines2d.AddBy2Points"
5198: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5199: stepName = "profile3.Lines2d.AddBy2Points"
5200: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5201: stepName = "profile3.Lines2d.AddBy2Points"
5202: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5203: stepName = "profile3.Relations2d.AddKeypoint"
5204: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5205: stepName = "profile3.Relations2d.AddKeypoint"
5206: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5207: stepName = "profile3.Relations2d.AddKeypoint"
5208: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5209: stepName = "profile3.Relations2d.AddKeypoint"
5210: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5211: stepName = "profile3.Relations2d.AddFix"
5212: profile3.Relations2d.AddFix(line4)
5213: stepName = "profile3.Relations2d.AddFix"
5214: profile3.Relations2d.AddFix(line6)
5215: stepName = "profile3.Dimensions.Constraint"
5216: profile3.Dimensions.Constraint = False
5217: stepName = "profile3.Dimensions.AddLength"
5218: dimension8 = profile3.Dimensions.AddLength(line4)
5219: stepName = "profile3.Dimensions.AddLength"
5220: dimension9 = profile3.Dimensions.AddLength(line5)
5221: stepName = "profile3.End"
5222: validation10 = profile3.[End](12)
5223: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5224: stepName = "profile3.Visible"
5225: profile3.Visible = False
5226: stepName = "doc.SetGlobalParameter"
5227: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5228: stepName = "doc.SetGlobalParameter"
5229: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5230: stepName = "doc.SetGlobalParameter"
5231: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5232: stepName = "helpers.BodyVolume"
5233: volume11 = BodyVolume(doc)
5234: stepName = "doc.Models.AddBaseTab"
5235: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5236: stepName = "helpers.CheckFeature"
5237: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5238: stepName = "helpers.BodyVolume"
5239: volume12 = BodyVolume(doc)
5240: stepName = "helpers.MultiFlange"
5241: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""tear"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
5242: stepName = "helpers.CheckFeature"
5243: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03d"
5245: stepName = "helpers.BasePlane"
5246: plane1 = BasePlane(doc, "XY")
5247: stepName = "doc.ProfileSets.Add"
5248: ps2 = doc.ProfileSets.Add()
5249: stepName = "ps2.Profiles.Add"
5250: profile3 = ps2.Profiles.Add(plane1)
5251: stepName = "profile3.Lines2d.AddBy2Points"
5252: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5253: stepName = "profile3.Lines2d.AddBy2Points"
5254: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5255: stepName = "profile3.Lines2d.AddBy2Points"
5256: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5257: stepName = "profile3.Lines2d.AddBy2Points"
5258: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5259: stepName = "profile3.Relations2d.AddKeypoint"
5260: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5261: stepName = "profile3.Relations2d.AddKeypoint"
5262: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5263: stepName = "profile3.Relations2d.AddKeypoint"
5264: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5265: stepName = "profile3.Relations2d.AddKeypoint"
5266: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5267: stepName = "profile3.Relations2d.AddFix"
5268: profile3.Relations2d.AddFix(line4)
5269: stepName = "profile3.Relations2d.AddFix"
5270: profile3.Relations2d.AddFix(line6)
5271: stepName = "profile3.Dimensions.Constraint"
5272: profile3.Dimensions.Constraint = False
5273: stepName = "profile3.Dimensions.AddLength"
5274: dimension8 = profile3.Dimensions.AddLength(line4)
5275: stepName = "profile3.Dimensions.AddLength"
5276: dimension9 = profile3.Dimensions.AddLength(line5)
5277: stepName = "profile3.End"
5278: validation10 = profile3.[End](12)
5279: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5280: stepName = "profile3.Visible"
5281: profile3.Visible = False
5282: stepName = "doc.SetGlobalParameter"
5283: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5284: stepName = "doc.SetGlobalParameter"
5285: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5286: stepName = "doc.SetGlobalParameter"
5287: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5288: stepName = "helpers.BodyVolume"
5289: volume11 = BodyVolume(doc)
5290: stepName = "doc.Models.AddBaseTab"
5291: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5292: stepName = "helpers.CheckFeature"
5293: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5294: stepName = "helpers.BodyVolume"
5295: volume12 = BodyVolume(doc)
5296: stepName = "helpers.MultiFlange"
5297: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":5,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
5298: stepName = "helpers.CheckFeature"
5299: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03e"
5301: stepName = "helpers.BasePlane"
5302: plane1 = BasePlane(doc, "XY")
5303: stepName = "doc.ProfileSets.Add"
5304: ps2 = doc.ProfileSets.Add()
5305: stepName = "ps2.Profiles.Add"
5306: profile3 = ps2.Profiles.Add(plane1)
5307: stepName = "profile3.Lines2d.AddBy2Points"
5308: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5309: stepName = "profile3.Lines2d.AddBy2Points"
5310: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5311: stepName = "profile3.Lines2d.AddBy2Points"
5312: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5313: stepName = "profile3.Lines2d.AddBy2Points"
5314: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5315: stepName = "profile3.Relations2d.AddKeypoint"
5316: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5317: stepName = "profile3.Relations2d.AddKeypoint"
5318: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5319: stepName = "profile3.Relations2d.AddKeypoint"
5320: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5321: stepName = "profile3.Relations2d.AddKeypoint"
5322: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5323: stepName = "profile3.Relations2d.AddFix"
5324: profile3.Relations2d.AddFix(line4)
5325: stepName = "profile3.Relations2d.AddFix"
5326: profile3.Relations2d.AddFix(line6)
5327: stepName = "profile3.Dimensions.Constraint"
5328: profile3.Dimensions.Constraint = False
5329: stepName = "profile3.Dimensions.AddLength"
5330: dimension8 = profile3.Dimensions.AddLength(line4)
5331: stepName = "profile3.Dimensions.AddLength"
5332: dimension9 = profile3.Dimensions.AddLength(line5)
5333: stepName = "profile3.End"
5334: validation10 = profile3.[End](12)
5335: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5336: stepName = "profile3.Visible"
5337: profile3.Visible = False
5338: stepName = "doc.SetGlobalParameter"
5339: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5340: stepName = "doc.SetGlobalParameter"
5341: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5342: stepName = "doc.SetGlobalParameter"
5343: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5344: stepName = "helpers.BodyVolume"
5345: volume11 = BodyVolume(doc)
5346: stepName = "doc.Models.AddBaseTab"
5347: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5348: stepName = "helpers.CheckFeature"
5349: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5350: stepName = "helpers.BodyVolume"
5351: volume12 = BodyVolume(doc)
5352: stepName = "helpers.MultiFlange"
5353: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.8}", 0.002, 0.001, 0.44)
5354: stepName = "helpers.CheckFeature"
5355: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S04a"
5357: stepName = "helpers.BasePlane"
5358: plane1 = BasePlane(doc, "XY")
5359: stepName = "doc.ProfileSets.Add"
5360: ps2 = doc.ProfileSets.Add()
5361: stepName = "ps2.Profiles.Add"
5362: profile3 = ps2.Profiles.Add(plane1)
5363: stepName = "profile3.Lines2d.AddBy2Points"
5364: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5365: stepName = "profile3.Lines2d.AddBy2Points"
5366: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5367: stepName = "profile3.Lines2d.AddBy2Points"
5368: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5369: stepName = "profile3.Lines2d.AddBy2Points"
5370: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5371: stepName = "profile3.Relations2d.AddKeypoint"
5372: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5373: stepName = "profile3.Relations2d.AddKeypoint"
5374: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5375: stepName = "profile3.Relations2d.AddKeypoint"
5376: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5377: stepName = "profile3.Relations2d.AddKeypoint"
5378: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5379: stepName = "profile3.Relations2d.AddFix"
5380: profile3.Relations2d.AddFix(line4)
5381: stepName = "profile3.Relations2d.AddFix"
5382: profile3.Relations2d.AddFix(line6)
5383: stepName = "profile3.Dimensions.Constraint"
5384: profile3.Dimensions.Constraint = False
5385: stepName = "profile3.Dimensions.AddLength"
5386: dimension8 = profile3.Dimensions.AddLength(line4)
5387: stepName = "profile3.Dimensions.AddLength"
5388: dimension9 = profile3.Dimensions.AddLength(line5)
5389: stepName = "profile3.End"
5390: validation10 = profile3.[End](12)
5391: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5392: stepName = "profile3.Visible"
5393: profile3.Visible = False
5394: stepName = "doc.SetGlobalParameter"
5395: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5396: stepName = "doc.SetGlobalParameter"
5397: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5398: stepName = "doc.SetGlobalParameter"
5399: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5400: stepName = "helpers.BodyVolume"
5401: volume11 = BodyVolume(doc)
5402: stepName = "doc.Models.AddBaseTab"
5403: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5404: stepName = "helpers.CheckFeature"
5405: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5406: stepName = "helpers.EdgeAt"
5407: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5408: stepName = "helpers.FlangeDiagnostic"
5409: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5410: stepName = "helpers.BodyVolume"
5411: volume15 = BodyVolume(doc)
5412: stepName = "model.MultiEdgeFlanges.Add"
5413: array89 = TypedArray("Object", New Object() {edge12})
5414: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array89, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5415: stepName = "helpers.CheckFeature"
5416: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5417: stepName = "helpers.BodyVolume"
5418: volume16 = BodyVolume(doc)
5419: stepName = "helpers.MakeHem"
5420: hem17 = MakeHem(doc, model, "single", "-Y", 0.001, 0.008, 0.002, 0.44)
5421: stepName = "helpers.CheckFeature"
5422: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04b"
5424: stepName = "helpers.BasePlane"
5425: plane1 = BasePlane(doc, "XY")
5426: stepName = "doc.ProfileSets.Add"
5427: ps2 = doc.ProfileSets.Add()
5428: stepName = "ps2.Profiles.Add"
5429: profile3 = ps2.Profiles.Add(plane1)
5430: stepName = "profile3.Lines2d.AddBy2Points"
5431: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5432: stepName = "profile3.Lines2d.AddBy2Points"
5433: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5434: stepName = "profile3.Lines2d.AddBy2Points"
5435: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5436: stepName = "profile3.Lines2d.AddBy2Points"
5437: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5438: stepName = "profile3.Relations2d.AddKeypoint"
5439: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5440: stepName = "profile3.Relations2d.AddKeypoint"
5441: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5442: stepName = "profile3.Relations2d.AddKeypoint"
5443: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5444: stepName = "profile3.Relations2d.AddKeypoint"
5445: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5446: stepName = "profile3.Relations2d.AddFix"
5447: profile3.Relations2d.AddFix(line4)
5448: stepName = "profile3.Relations2d.AddFix"
5449: profile3.Relations2d.AddFix(line6)
5450: stepName = "profile3.Dimensions.Constraint"
5451: profile3.Dimensions.Constraint = False
5452: stepName = "profile3.Dimensions.AddLength"
5453: dimension8 = profile3.Dimensions.AddLength(line4)
5454: stepName = "profile3.Dimensions.AddLength"
5455: dimension9 = profile3.Dimensions.AddLength(line5)
5456: stepName = "profile3.End"
5457: validation10 = profile3.[End](12)
5458: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5459: stepName = "profile3.Visible"
5460: profile3.Visible = False
5461: stepName = "doc.SetGlobalParameter"
5462: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5463: stepName = "doc.SetGlobalParameter"
5464: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5465: stepName = "doc.SetGlobalParameter"
5466: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5467: stepName = "helpers.BodyVolume"
5468: volume11 = BodyVolume(doc)
5469: stepName = "doc.Models.AddBaseTab"
5470: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5471: stepName = "helpers.CheckFeature"
5472: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5473: stepName = "helpers.EdgeAt"
5474: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5475: stepName = "helpers.FlangeDiagnostic"
5476: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5477: stepName = "helpers.BodyVolume"
5478: volume15 = BodyVolume(doc)
5479: stepName = "model.MultiEdgeFlanges.Add"
5480: array90 = TypedArray("Object", New Object() {edge12})
5481: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array90, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5482: stepName = "helpers.CheckFeature"
5483: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5484: stepName = "helpers.BodyVolume"
5485: volume16 = BodyVolume(doc)
5486: stepName = "helpers.MakeHem"
5487: hem17 = MakeHem(doc, model, "single", "-Y", 0.0015, 0.008, 0.002, 0.44)
5488: stepName = "helpers.CheckFeature"
5489: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04c"
5491: stepName = "helpers.BasePlane"
5492: plane1 = BasePlane(doc, "XY")
5493: stepName = "doc.ProfileSets.Add"
5494: ps2 = doc.ProfileSets.Add()
5495: stepName = "ps2.Profiles.Add"
5496: profile3 = ps2.Profiles.Add(plane1)
5497: stepName = "profile3.Lines2d.AddBy2Points"
5498: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5499: stepName = "profile3.Lines2d.AddBy2Points"
5500: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5501: stepName = "profile3.Lines2d.AddBy2Points"
5502: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5503: stepName = "profile3.Lines2d.AddBy2Points"
5504: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5505: stepName = "profile3.Relations2d.AddKeypoint"
5506: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5507: stepName = "profile3.Relations2d.AddKeypoint"
5508: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5509: stepName = "profile3.Relations2d.AddKeypoint"
5510: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5511: stepName = "profile3.Relations2d.AddKeypoint"
5512: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5513: stepName = "profile3.Relations2d.AddFix"
5514: profile3.Relations2d.AddFix(line4)
5515: stepName = "profile3.Relations2d.AddFix"
5516: profile3.Relations2d.AddFix(line6)
5517: stepName = "profile3.Dimensions.Constraint"
5518: profile3.Dimensions.Constraint = False
5519: stepName = "profile3.Dimensions.AddLength"
5520: dimension8 = profile3.Dimensions.AddLength(line4)
5521: stepName = "profile3.Dimensions.AddLength"
5522: dimension9 = profile3.Dimensions.AddLength(line5)
5523: stepName = "profile3.End"
5524: validation10 = profile3.[End](12)
5525: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5526: stepName = "profile3.Visible"
5527: profile3.Visible = False
5528: stepName = "doc.SetGlobalParameter"
5529: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5530: stepName = "doc.SetGlobalParameter"
5531: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5532: stepName = "doc.SetGlobalParameter"
5533: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5534: stepName = "helpers.BodyVolume"
5535: volume11 = BodyVolume(doc)
5536: stepName = "doc.Models.AddBaseTab"
5537: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5538: stepName = "helpers.CheckFeature"
5539: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5540: stepName = "helpers.EdgeAt"
5541: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5542: stepName = "helpers.FlangeDiagnostic"
5543: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5544: stepName = "helpers.BodyVolume"
5545: volume15 = BodyVolume(doc)
5546: stepName = "model.MultiEdgeFlanges.Add"
5547: array91 = TypedArray("Object", New Object() {edge12})
5548: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array91, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5549: stepName = "helpers.CheckFeature"
5550: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5551: stepName = "helpers.BodyVolume"
5552: volume16 = BodyVolume(doc)
5553: stepName = "helpers.MakeHem"
5554: hem17 = MakeHem(doc, model, "double", "-Y", -1.0, -1.0, 0.002, 0.44)
5555: stepName = "helpers.CheckFeature"
5556: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04d"
5558: stepName = "helpers.BasePlane"
5559: plane1 = BasePlane(doc, "XY")
5560: stepName = "doc.ProfileSets.Add"
5561: ps2 = doc.ProfileSets.Add()
5562: stepName = "ps2.Profiles.Add"
5563: profile3 = ps2.Profiles.Add(plane1)
5564: stepName = "profile3.Lines2d.AddBy2Points"
5565: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5566: stepName = "profile3.Lines2d.AddBy2Points"
5567: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5568: stepName = "profile3.Lines2d.AddBy2Points"
5569: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5570: stepName = "profile3.Lines2d.AddBy2Points"
5571: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5572: stepName = "profile3.Relations2d.AddKeypoint"
5573: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5574: stepName = "profile3.Relations2d.AddKeypoint"
5575: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5576: stepName = "profile3.Relations2d.AddKeypoint"
5577: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5578: stepName = "profile3.Relations2d.AddKeypoint"
5579: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5580: stepName = "profile3.Relations2d.AddFix"
5581: profile3.Relations2d.AddFix(line4)
5582: stepName = "profile3.Relations2d.AddFix"
5583: profile3.Relations2d.AddFix(line6)
5584: stepName = "profile3.Dimensions.Constraint"
5585: profile3.Dimensions.Constraint = False
5586: stepName = "profile3.Dimensions.AddLength"
5587: dimension8 = profile3.Dimensions.AddLength(line4)
5588: stepName = "profile3.Dimensions.AddLength"
5589: dimension9 = profile3.Dimensions.AddLength(line5)
5590: stepName = "profile3.End"
5591: validation10 = profile3.[End](12)
5592: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5593: stepName = "profile3.Visible"
5594: profile3.Visible = False
5595: stepName = "doc.SetGlobalParameter"
5596: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5597: stepName = "doc.SetGlobalParameter"
5598: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5599: stepName = "doc.SetGlobalParameter"
5600: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5601: stepName = "helpers.BodyVolume"
5602: volume11 = BodyVolume(doc)
5603: stepName = "doc.Models.AddBaseTab"
5604: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5605: stepName = "helpers.CheckFeature"
5606: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5607: stepName = "helpers.EdgeAt"
5608: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5609: stepName = "helpers.FlangeDiagnostic"
5610: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5611: stepName = "helpers.BodyVolume"
5612: volume15 = BodyVolume(doc)
5613: stepName = "model.MultiEdgeFlanges.Add"
5614: array92 = TypedArray("Object", New Object() {edge12})
5615: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array92, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5616: stepName = "helpers.CheckFeature"
5617: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5618: stepName = "helpers.BodyVolume"
5619: volume16 = BodyVolume(doc)
5620: stepName = "helpers.MakeHem"
5621: hem17 = MakeHem(doc, model, "teardrop", "-Y", -1.0, -1.0, 0.002, 0.44)
5622: stepName = "helpers.CheckFeature"
5623: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04e"
5625: stepName = "helpers.BasePlane"
5626: plane1 = BasePlane(doc, "XY")
5627: stepName = "doc.ProfileSets.Add"
5628: ps2 = doc.ProfileSets.Add()
5629: stepName = "ps2.Profiles.Add"
5630: profile3 = ps2.Profiles.Add(plane1)
5631: stepName = "profile3.Lines2d.AddBy2Points"
5632: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5633: stepName = "profile3.Lines2d.AddBy2Points"
5634: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5635: stepName = "profile3.Lines2d.AddBy2Points"
5636: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5637: stepName = "profile3.Lines2d.AddBy2Points"
5638: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5639: stepName = "profile3.Relations2d.AddKeypoint"
5640: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5641: stepName = "profile3.Relations2d.AddKeypoint"
5642: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5643: stepName = "profile3.Relations2d.AddKeypoint"
5644: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5645: stepName = "profile3.Relations2d.AddKeypoint"
5646: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5647: stepName = "profile3.Relations2d.AddFix"
5648: profile3.Relations2d.AddFix(line4)
5649: stepName = "profile3.Relations2d.AddFix"
5650: profile3.Relations2d.AddFix(line6)
5651: stepName = "profile3.Dimensions.Constraint"
5652: profile3.Dimensions.Constraint = False
5653: stepName = "profile3.Dimensions.AddLength"
5654: dimension8 = profile3.Dimensions.AddLength(line4)
5655: stepName = "profile3.Dimensions.AddLength"
5656: dimension9 = profile3.Dimensions.AddLength(line5)
5657: stepName = "profile3.End"
5658: validation10 = profile3.[End](12)
5659: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5660: stepName = "profile3.Visible"
5661: profile3.Visible = False
5662: stepName = "doc.SetGlobalParameter"
5663: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5664: stepName = "doc.SetGlobalParameter"
5665: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5666: stepName = "doc.SetGlobalParameter"
5667: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5668: stepName = "helpers.BodyVolume"
5669: volume11 = BodyVolume(doc)
5670: stepName = "doc.Models.AddBaseTab"
5671: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5672: stepName = "helpers.CheckFeature"
5673: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5674: stepName = "helpers.EdgeAt"
5675: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5676: stepName = "helpers.FlangeDiagnostic"
5677: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5678: stepName = "helpers.BodyVolume"
5679: volume15 = BodyVolume(doc)
5680: stepName = "model.MultiEdgeFlanges.Add"
5681: array93 = TypedArray("Object", New Object() {edge12})
5682: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array93, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5683: stepName = "helpers.CheckFeature"
5684: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5685: stepName = "helpers.BodyVolume"
5686: volume16 = BodyVolume(doc)
5687: stepName = "helpers.MakeHem"
5688: hem17 = MakeHem(doc, model, "rolled", "-Y", -1.0, -1.0, 0.002, 0.44)
5689: stepName = "helpers.CheckFeature"
5690: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04f"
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
5743: stepName = "helpers.FlangeDiagnostic"
5744: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5745: stepName = "helpers.BodyVolume"
5746: volume15 = BodyVolume(doc)
5747: stepName = "model.MultiEdgeFlanges.Add"
5748: array94 = TypedArray("Object", New Object() {edge12})
5749: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array94, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5750: stepName = "helpers.CheckFeature"
5751: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5752: stepName = "helpers.BodyVolume"
5753: volume16 = BodyVolume(doc)
5754: stepName = "helpers.MakeHem"
5755: hem17 = MakeHem(doc, model, "single", "+Y", 0.001, 0.008, 0.002, 0.44)
5756: stepName = "helpers.CheckFeature"
5757: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04g"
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
5815: array95 = TypedArray("Object", New Object() {edge12})
5816: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array95, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5817: stepName = "helpers.CheckFeature"
5818: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5819: stepName = "helpers.BodyVolume"
5820: volume16 = BodyVolume(doc)
5821: stepName = "helpers.MakeHem"
5822: hem17 = MakeHem(doc, model, "single", "-Y", 0.001, 0.012, 0.002, 0.44)
5823: stepName = "helpers.CheckFeature"
5824: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S05a"
5826: stepName = "helpers.BasePlane"
5827: plane1 = BasePlane(doc, "XY")
5828: stepName = "doc.ProfileSets.Add"
5829: ps2 = doc.ProfileSets.Add()
5830: stepName = "ps2.Profiles.Add"
5831: profile3 = ps2.Profiles.Add(plane1)
5832: stepName = "profile3.Lines2d.AddBy2Points"
5833: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5834: stepName = "profile3.Lines2d.AddBy2Points"
5835: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5836: stepName = "profile3.Lines2d.AddBy2Points"
5837: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5838: stepName = "profile3.Lines2d.AddBy2Points"
5839: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5840: stepName = "profile3.Relations2d.AddKeypoint"
5841: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5842: stepName = "profile3.Relations2d.AddKeypoint"
5843: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5844: stepName = "profile3.Relations2d.AddKeypoint"
5845: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5846: stepName = "profile3.Relations2d.AddKeypoint"
5847: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5848: stepName = "profile3.Relations2d.AddFix"
5849: profile3.Relations2d.AddFix(line4)
5850: stepName = "profile3.Relations2d.AddFix"
5851: profile3.Relations2d.AddFix(line6)
5852: stepName = "profile3.Dimensions.Constraint"
5853: profile3.Dimensions.Constraint = False
5854: stepName = "profile3.Dimensions.AddLength"
5855: dimension8 = profile3.Dimensions.AddLength(line4)
5856: stepName = "profile3.Dimensions.AddLength"
5857: dimension9 = profile3.Dimensions.AddLength(line5)
5858: stepName = "profile3.End"
5859: validation10 = profile3.[End](12)
5860: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5861: stepName = "profile3.Visible"
5862: profile3.Visible = False
5863: stepName = "doc.SetGlobalParameter"
5864: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5865: stepName = "doc.SetGlobalParameter"
5866: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5867: stepName = "doc.SetGlobalParameter"
5868: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5869: stepName = "helpers.BodyVolume"
5870: volume11 = BodyVolume(doc)
5871: stepName = "doc.Models.AddBaseTab"
5872: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5873: stepName = "helpers.CheckFeature"
5874: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5875: stepName = "helpers.BodyVolume"
5876: volume12 = BodyVolume(doc)
5877: stepName = "helpers.MultiFlange"
5878: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
5879: stepName = "helpers.CheckFeature"
5880: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
5881: stepName = "helpers.MakeFlatPattern"
5882: MakeFlatPattern(doc, model)
            Case "S06a"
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
5935: stepName = "helpers.FlangeDiagnostic"
5936: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5937: stepName = "helpers.BodyVolume"
5938: volume15 = BodyVolume(doc)
5939: stepName = "model.MultiEdgeFlanges.Add"
5940: array96 = TypedArray("Object", New Object() {edge12})
5941: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array96, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), ApiConstant("FlangeFeatureConstants", "seFlangeBendReliefRound"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5942: stepName = "helpers.CheckFeature"
5943: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5944: stepName = "helpers.FlangeRelief"
5945: FlangeRelief(flange14, "round", 0.003, -1.0)
            Case "S06b"
5947: stepName = "helpers.BasePlane"
5948: plane1 = BasePlane(doc, "XY")
5949: stepName = "doc.ProfileSets.Add"
5950: ps2 = doc.ProfileSets.Add()
5951: stepName = "ps2.Profiles.Add"
5952: profile3 = ps2.Profiles.Add(plane1)
5953: stepName = "profile3.Lines2d.AddBy2Points"
5954: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5955: stepName = "profile3.Lines2d.AddBy2Points"
5956: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5957: stepName = "profile3.Lines2d.AddBy2Points"
5958: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5959: stepName = "profile3.Lines2d.AddBy2Points"
5960: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5961: stepName = "profile3.Relations2d.AddKeypoint"
5962: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5963: stepName = "profile3.Relations2d.AddKeypoint"
5964: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5965: stepName = "profile3.Relations2d.AddKeypoint"
5966: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5967: stepName = "profile3.Relations2d.AddKeypoint"
5968: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5969: stepName = "profile3.Relations2d.AddFix"
5970: profile3.Relations2d.AddFix(line4)
5971: stepName = "profile3.Relations2d.AddFix"
5972: profile3.Relations2d.AddFix(line6)
5973: stepName = "profile3.Dimensions.Constraint"
5974: profile3.Dimensions.Constraint = False
5975: stepName = "profile3.Dimensions.AddLength"
5976: dimension8 = profile3.Dimensions.AddLength(line4)
5977: stepName = "profile3.Dimensions.AddLength"
5978: dimension9 = profile3.Dimensions.AddLength(line5)
5979: stepName = "profile3.End"
5980: validation10 = profile3.[End](12)
5981: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5982: stepName = "profile3.Visible"
5983: profile3.Visible = False
5984: stepName = "doc.SetGlobalParameter"
5985: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5986: stepName = "doc.SetGlobalParameter"
5987: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5988: stepName = "doc.SetGlobalParameter"
5989: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5990: stepName = "helpers.BodyVolume"
5991: volume11 = BodyVolume(doc)
5992: stepName = "doc.Models.AddBaseTab"
5993: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5994: stepName = "helpers.CheckFeature"
5995: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5996: stepName = "helpers.EdgeAt"
5997: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5998: stepName = "helpers.FlangeDiagnostic"
5999: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6000: stepName = "helpers.BodyVolume"
6001: volume15 = BodyVolume(doc)
6002: stepName = "model.MultiEdgeFlanges.Add"
6003: array97 = TypedArray("Object", New Object() {edge12})
6004: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array97, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6005: stepName = "helpers.CheckFeature"
6006: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6007: stepName = "helpers.FlangeRelief"
6008: FlangeRelief(flange14, "straight", 0.003, -1.0)
            Case "S06c"
6010: stepName = "helpers.BasePlane"
6011: plane1 = BasePlane(doc, "XY")
6012: stepName = "doc.ProfileSets.Add"
6013: ps2 = doc.ProfileSets.Add()
6014: stepName = "ps2.Profiles.Add"
6015: profile3 = ps2.Profiles.Add(plane1)
6016: stepName = "profile3.Lines2d.AddBy2Points"
6017: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6018: stepName = "profile3.Lines2d.AddBy2Points"
6019: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6020: stepName = "profile3.Lines2d.AddBy2Points"
6021: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6022: stepName = "profile3.Lines2d.AddBy2Points"
6023: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6024: stepName = "profile3.Relations2d.AddKeypoint"
6025: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6026: stepName = "profile3.Relations2d.AddKeypoint"
6027: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6028: stepName = "profile3.Relations2d.AddKeypoint"
6029: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6030: stepName = "profile3.Relations2d.AddKeypoint"
6031: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6032: stepName = "profile3.Relations2d.AddFix"
6033: profile3.Relations2d.AddFix(line4)
6034: stepName = "profile3.Relations2d.AddFix"
6035: profile3.Relations2d.AddFix(line6)
6036: stepName = "profile3.Dimensions.Constraint"
6037: profile3.Dimensions.Constraint = False
6038: stepName = "profile3.Dimensions.AddLength"
6039: dimension8 = profile3.Dimensions.AddLength(line4)
6040: stepName = "profile3.Dimensions.AddLength"
6041: dimension9 = profile3.Dimensions.AddLength(line5)
6042: stepName = "profile3.End"
6043: validation10 = profile3.[End](12)
6044: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6045: stepName = "profile3.Visible"
6046: profile3.Visible = False
6047: stepName = "doc.SetGlobalParameter"
6048: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6049: stepName = "doc.SetGlobalParameter"
6050: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6051: stepName = "doc.SetGlobalParameter"
6052: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6053: stepName = "helpers.BodyVolume"
6054: volume11 = BodyVolume(doc)
6055: stepName = "doc.Models.AddBaseTab"
6056: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6057: stepName = "helpers.CheckFeature"
6058: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6059: stepName = "helpers.EdgeAt"
6060: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6061: stepName = "helpers.FlangeDiagnostic"
6062: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6063: stepName = "helpers.BodyVolume"
6064: volume15 = BodyVolume(doc)
6065: stepName = "model.MultiEdgeFlanges.Add"
6066: array98 = TypedArray("Object", New Object() {edge12})
6067: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array98, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6068: stepName = "helpers.CheckFeature"
6069: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6070: stepName = "helpers.FlangeRelief"
6071: FlangeRelief(flange14, "default", 0.003, -1.0)
            Case "S06d"
6073: stepName = "helpers.BasePlane"
6074: plane1 = BasePlane(doc, "XY")
6075: stepName = "doc.ProfileSets.Add"
6076: ps2 = doc.ProfileSets.Add()
6077: stepName = "ps2.Profiles.Add"
6078: profile3 = ps2.Profiles.Add(plane1)
6079: stepName = "profile3.Lines2d.AddBy2Points"
6080: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6081: stepName = "profile3.Lines2d.AddBy2Points"
6082: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6083: stepName = "profile3.Lines2d.AddBy2Points"
6084: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6085: stepName = "profile3.Lines2d.AddBy2Points"
6086: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6087: stepName = "profile3.Relations2d.AddKeypoint"
6088: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6089: stepName = "profile3.Relations2d.AddKeypoint"
6090: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6091: stepName = "profile3.Relations2d.AddKeypoint"
6092: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6093: stepName = "profile3.Relations2d.AddKeypoint"
6094: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6095: stepName = "profile3.Relations2d.AddFix"
6096: profile3.Relations2d.AddFix(line4)
6097: stepName = "profile3.Relations2d.AddFix"
6098: profile3.Relations2d.AddFix(line6)
6099: stepName = "profile3.Dimensions.Constraint"
6100: profile3.Dimensions.Constraint = False
6101: stepName = "profile3.Dimensions.AddLength"
6102: dimension8 = profile3.Dimensions.AddLength(line4)
6103: stepName = "profile3.Dimensions.AddLength"
6104: dimension9 = profile3.Dimensions.AddLength(line5)
6105: stepName = "profile3.End"
6106: validation10 = profile3.[End](12)
6107: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6108: stepName = "profile3.Visible"
6109: profile3.Visible = False
6110: stepName = "doc.SetGlobalParameter"
6111: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6112: stepName = "doc.SetGlobalParameter"
6113: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6114: stepName = "doc.SetGlobalParameter"
6115: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6116: stepName = "helpers.BodyVolume"
6117: volume11 = BodyVolume(doc)
6118: stepName = "doc.Models.AddBaseTab"
6119: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6120: stepName = "helpers.CheckFeature"
6121: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6122: stepName = "helpers.EdgeAt"
6123: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6124: stepName = "helpers.FlangeDiagnostic"
6125: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6126: stepName = "helpers.BodyVolume"
6127: volume15 = BodyVolume(doc)
6128: stepName = "model.MultiEdgeFlanges.Add"
6129: array99 = TypedArray("Object", New Object() {edge12})
6130: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array99, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), ApiConstant("FlangeFeatureConstants", "seFlangeBendReliefRound"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6131: stepName = "helpers.CheckFeature"
6132: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6133: stepName = "helpers.FlangeRelief"
6134: FlangeRelief(flange14, "round", -1.0, -1.0)
            Case "S07a"
6136: stepName = "helpers.BasePlane"
6137: plane1 = BasePlane(doc, "XY")
6138: stepName = "doc.ProfileSets.Add"
6139: ps2 = doc.ProfileSets.Add()
6140: stepName = "ps2.Profiles.Add"
6141: profile3 = ps2.Profiles.Add(plane1)
6142: stepName = "profile3.Lines2d.AddBy2Points"
6143: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6144: stepName = "profile3.Lines2d.AddBy2Points"
6145: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6146: stepName = "profile3.Lines2d.AddBy2Points"
6147: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6148: stepName = "profile3.Lines2d.AddBy2Points"
6149: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6150: stepName = "profile3.Relations2d.AddKeypoint"
6151: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6152: stepName = "profile3.Relations2d.AddKeypoint"
6153: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6154: stepName = "profile3.Relations2d.AddKeypoint"
6155: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6156: stepName = "profile3.Relations2d.AddKeypoint"
6157: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6158: stepName = "profile3.Relations2d.AddFix"
6159: profile3.Relations2d.AddFix(line4)
6160: stepName = "profile3.Relations2d.AddFix"
6161: profile3.Relations2d.AddFix(line6)
6162: stepName = "profile3.Dimensions.Constraint"
6163: profile3.Dimensions.Constraint = False
6164: stepName = "profile3.Dimensions.AddLength"
6165: dimension8 = profile3.Dimensions.AddLength(line4)
6166: stepName = "profile3.Dimensions.AddLength"
6167: dimension9 = profile3.Dimensions.AddLength(line5)
6168: stepName = "profile3.End"
6169: validation10 = profile3.[End](12)
6170: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6171: stepName = "profile3.Visible"
6172: profile3.Visible = False
6173: stepName = "doc.SetGlobalParameter"
6174: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6175: stepName = "doc.SetGlobalParameter"
6176: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6177: stepName = "doc.SetGlobalParameter"
6178: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6179: stepName = "helpers.BodyVolume"
6180: volume11 = BodyVolume(doc)
6181: stepName = "doc.Models.AddBaseTab"
6182: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6183: stepName = "helpers.CheckFeature"
6184: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6185: stepName = "helpers.EdgeAt"
6186: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
6187: stepName = "helpers.BodyVolume"
6188: volume14 = BodyVolume(doc)
6189: stepName = "model.Rounds.Add"
6190: array100 = TypedArray("Edge", New Object() {edge12})
6191: array101 = TypedArray("Double", New Object() {0.003})
6192: round13 = model.Rounds.Add(1, array100, array101)
6193: stepName = "helpers.CheckFeature"
6194: CheckFeature(doc, round13, volume14, "change", "model.Rounds.Add", False)
            Case "S07b"
6196: stepName = "helpers.BasePlane"
6197: plane1 = BasePlane(doc, "XY")
6198: stepName = "doc.ProfileSets.Add"
6199: ps2 = doc.ProfileSets.Add()
6200: stepName = "ps2.Profiles.Add"
6201: profile3 = ps2.Profiles.Add(plane1)
6202: stepName = "profile3.Lines2d.AddBy2Points"
6203: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6204: stepName = "profile3.Lines2d.AddBy2Points"
6205: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6206: stepName = "profile3.Lines2d.AddBy2Points"
6207: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6208: stepName = "profile3.Lines2d.AddBy2Points"
6209: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6210: stepName = "profile3.Relations2d.AddKeypoint"
6211: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6212: stepName = "profile3.Relations2d.AddKeypoint"
6213: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6214: stepName = "profile3.Relations2d.AddKeypoint"
6215: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6216: stepName = "profile3.Relations2d.AddKeypoint"
6217: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6218: stepName = "profile3.Relations2d.AddFix"
6219: profile3.Relations2d.AddFix(line4)
6220: stepName = "profile3.Relations2d.AddFix"
6221: profile3.Relations2d.AddFix(line6)
6222: stepName = "profile3.Dimensions.Constraint"
6223: profile3.Dimensions.Constraint = False
6224: stepName = "profile3.Dimensions.AddLength"
6225: dimension8 = profile3.Dimensions.AddLength(line4)
6226: stepName = "profile3.Dimensions.AddLength"
6227: dimension9 = profile3.Dimensions.AddLength(line5)
6228: stepName = "profile3.End"
6229: validation10 = profile3.[End](12)
6230: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6231: stepName = "profile3.Visible"
6232: profile3.Visible = False
6233: stepName = "doc.SetGlobalParameter"
6234: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6235: stepName = "doc.SetGlobalParameter"
6236: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6237: stepName = "doc.SetGlobalParameter"
6238: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6239: stepName = "helpers.BodyVolume"
6240: volume11 = BodyVolume(doc)
6241: stepName = "doc.Models.AddBaseTab"
6242: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6243: stepName = "helpers.CheckFeature"
6244: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6245: stepName = "helpers.EdgeAt"
6246: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
6247: stepName = "helpers.BodyVolume"
6248: volume14 = BodyVolume(doc)
6249: stepName = "model.Rounds.Add"
6250: array102 = TypedArray("Edge", New Object() {edge12})
6251: array103 = TypedArray("Double", New Object() {0.005})
6252: round13 = model.Rounds.Add(1, array102, array103)
6253: stepName = "helpers.CheckFeature"
6254: CheckFeature(doc, round13, volume14, "change", "model.Rounds.Add", False)
            Case "S07c"
6256: stepName = "helpers.BasePlane"
6257: plane1 = BasePlane(doc, "XY")
6258: stepName = "doc.ProfileSets.Add"
6259: ps2 = doc.ProfileSets.Add()
6260: stepName = "ps2.Profiles.Add"
6261: profile3 = ps2.Profiles.Add(plane1)
6262: stepName = "profile3.Lines2d.AddBy2Points"
6263: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6264: stepName = "profile3.Lines2d.AddBy2Points"
6265: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6266: stepName = "profile3.Lines2d.AddBy2Points"
6267: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6268: stepName = "profile3.Lines2d.AddBy2Points"
6269: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6270: stepName = "profile3.Relations2d.AddKeypoint"
6271: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6272: stepName = "profile3.Relations2d.AddKeypoint"
6273: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6274: stepName = "profile3.Relations2d.AddKeypoint"
6275: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6276: stepName = "profile3.Relations2d.AddKeypoint"
6277: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6278: stepName = "profile3.Relations2d.AddFix"
6279: profile3.Relations2d.AddFix(line4)
6280: stepName = "profile3.Relations2d.AddFix"
6281: profile3.Relations2d.AddFix(line6)
6282: stepName = "profile3.Dimensions.Constraint"
6283: profile3.Dimensions.Constraint = False
6284: stepName = "profile3.Dimensions.AddLength"
6285: dimension8 = profile3.Dimensions.AddLength(line4)
6286: stepName = "profile3.Dimensions.AddLength"
6287: dimension9 = profile3.Dimensions.AddLength(line5)
6288: stepName = "profile3.End"
6289: validation10 = profile3.[End](12)
6290: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6291: stepName = "profile3.Visible"
6292: profile3.Visible = False
6293: stepName = "doc.SetGlobalParameter"
6294: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6295: stepName = "doc.SetGlobalParameter"
6296: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6297: stepName = "doc.SetGlobalParameter"
6298: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6299: stepName = "helpers.BodyVolume"
6300: volume11 = BodyVolume(doc)
6301: stepName = "doc.Models.AddBaseTab"
6302: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6303: stepName = "helpers.CheckFeature"
6304: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6305: stepName = "helpers.EdgeAt"
6306: edge12 = EdgeAt(model, 0.0, 0.0, 0.001, 2)
6307: stepName = "helpers.EdgeAt"
6308: edge13 = EdgeAt(model, 0.1, 0.0, 0.001, 2)
6309: stepName = "helpers.EdgeAt"
6310: edge14 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
6311: stepName = "helpers.EdgeAt"
6312: edge15 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
6313: stepName = "helpers.BodyVolume"
6314: volume17 = BodyVolume(doc)
6315: stepName = "model.Rounds.Add"
6316: array104 = TypedArray("Edge", New Object() {edge12, edge13, edge14, edge15})
6317: array105 = TypedArray("Double", New Object() {0.003, 0.003, 0.003, 0.003})
6318: round16 = model.Rounds.Add(4, array104, array105)
6319: stepName = "helpers.CheckFeature"
6320: CheckFeature(doc, round16, volume17, "change", "model.Rounds.Add", False)
            Case "S13a"
6322: stepName = "helpers.BasePlane"
6323: plane1 = BasePlane(doc, "XY")
6324: stepName = "doc.ProfileSets.Add"
6325: ps2 = doc.ProfileSets.Add()
6326: stepName = "ps2.Profiles.Add"
6327: profile3 = ps2.Profiles.Add(plane1)
6328: stepName = "profile3.Lines2d.AddBy2Points"
6329: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6330: stepName = "profile3.Lines2d.AddBy2Points"
6331: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6332: stepName = "profile3.Lines2d.AddBy2Points"
6333: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6334: stepName = "profile3.Lines2d.AddBy2Points"
6335: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6336: stepName = "profile3.Relations2d.AddKeypoint"
6337: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6338: stepName = "profile3.Relations2d.AddKeypoint"
6339: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6340: stepName = "profile3.Relations2d.AddKeypoint"
6341: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6342: stepName = "profile3.Relations2d.AddKeypoint"
6343: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6344: stepName = "profile3.Relations2d.AddFix"
6345: profile3.Relations2d.AddFix(line4)
6346: stepName = "profile3.Relations2d.AddFix"
6347: profile3.Relations2d.AddFix(line6)
6348: stepName = "profile3.Dimensions.Constraint"
6349: profile3.Dimensions.Constraint = False
6350: stepName = "profile3.Dimensions.AddLength"
6351: dimension8 = profile3.Dimensions.AddLength(line4)
6352: stepName = "profile3.Dimensions.AddLength"
6353: dimension9 = profile3.Dimensions.AddLength(line5)
6354: stepName = "profile3.End"
6355: validation10 = profile3.[End](12)
6356: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6357: stepName = "profile3.Visible"
6358: profile3.Visible = False
6359: stepName = "doc.SetGlobalParameter"
6360: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6361: stepName = "doc.SetGlobalParameter"
6362: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6363: stepName = "doc.SetGlobalParameter"
6364: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6365: stepName = "helpers.BodyVolume"
6366: volume11 = BodyVolume(doc)
6367: stepName = "doc.Models.AddBaseTab"
6368: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6369: stepName = "helpers.CheckFeature"
6370: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6371: stepName = "helpers.FaceAt"
6372: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
6373: stepName = "doc.RefPlanes.AddParallelByDistance"
6374: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
6375: stepName = "doc.ProfileSets.Add"
6376: ps14 = doc.ProfileSets.Add()
6377: stepName = "ps14.Profiles.Add"
6378: profile15 = ps14.Profiles.Add(plane13)
6379: stepName = "profile15.Holes2d.Add"
6380: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
6381: stepName = "profile15.End"
6382: validation17 = profile15.[End](1)
6383: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
6384: stepName = "profile15.Visible"
6385: profile15.Visible = False
6386: stepName = "doc.HoleDataCollection.Add"
6387: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
6388: stepName = "helpers.BodyVolume"
6389: volume20 = BodyVolume(doc)
6390: stepName = "model.Holes.AddThroughAll"
6391: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
6392: stepName = "helpers.CheckFeature"
6393: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
            Case "S13b"
6395: stepName = "helpers.BasePlane"
6396: plane1 = BasePlane(doc, "XY")
6397: stepName = "doc.ProfileSets.Add"
6398: ps2 = doc.ProfileSets.Add()
6399: stepName = "ps2.Profiles.Add"
6400: profile3 = ps2.Profiles.Add(plane1)
6401: stepName = "profile3.Lines2d.AddBy2Points"
6402: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6403: stepName = "profile3.Lines2d.AddBy2Points"
6404: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6405: stepName = "profile3.Lines2d.AddBy2Points"
6406: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6407: stepName = "profile3.Lines2d.AddBy2Points"
6408: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6409: stepName = "profile3.Relations2d.AddKeypoint"
6410: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6411: stepName = "profile3.Relations2d.AddKeypoint"
6412: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6413: stepName = "profile3.Relations2d.AddKeypoint"
6414: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6415: stepName = "profile3.Relations2d.AddKeypoint"
6416: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6417: stepName = "profile3.Relations2d.AddFix"
6418: profile3.Relations2d.AddFix(line4)
6419: stepName = "profile3.Relations2d.AddFix"
6420: profile3.Relations2d.AddFix(line6)
6421: stepName = "profile3.Dimensions.Constraint"
6422: profile3.Dimensions.Constraint = False
6423: stepName = "profile3.Dimensions.AddLength"
6424: dimension8 = profile3.Dimensions.AddLength(line4)
6425: stepName = "profile3.Dimensions.AddLength"
6426: dimension9 = profile3.Dimensions.AddLength(line5)
6427: stepName = "profile3.End"
6428: validation10 = profile3.[End](12)
6429: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6430: stepName = "profile3.Visible"
6431: profile3.Visible = False
6432: stepName = "doc.SetGlobalParameter"
6433: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6434: stepName = "doc.SetGlobalParameter"
6435: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6436: stepName = "doc.SetGlobalParameter"
6437: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6438: stepName = "helpers.BodyVolume"
6439: volume11 = BodyVolume(doc)
6440: stepName = "doc.Models.AddBaseTab"
6441: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6442: stepName = "helpers.CheckFeature"
6443: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6444: stepName = "helpers.FaceAt"
6445: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
6446: stepName = "doc.RefPlanes.AddParallelByDistance"
6447: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
6448: stepName = "doc.ProfileSets.Add"
6449: ps14 = doc.ProfileSets.Add()
6450: stepName = "ps14.Profiles.Add"
6451: profile15 = ps14.Profiles.Add(plane13)
6452: stepName = "profile15.Holes2d.Add"
6453: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
6454: stepName = "profile15.End"
6455: validation17 = profile15.[End](1)
6456: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
6457: stepName = "profile15.Visible"
6458: profile15.Visible = False
6459: stepName = "doc.HoleDataCollection.Add"
6460: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
6461: stepName = "helpers.BodyVolume"
6462: volume20 = BodyVolume(doc)
6463: stepName = "model.Holes.AddThroughAll"
6464: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
6465: stepName = "helpers.CheckFeature"
6466: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
6467: stepName = "helpers.BasePlane"
6468: plane21 = BasePlane(doc, "XY")
6469: stepName = "helpers.BodyVolume"
6470: volume23 = BodyVolume(doc)
6471: stepName = "model.Patterns.AddByRectangular"
6472: array106 = TypedArray("Hole", New Object() {hole19})
6473: pattern22 = model.Patterns.AddByRectangular(1, array106, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
6474: stepName = "helpers.CheckFeature"
6475: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
            Case "S13c"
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
6526: stepName = "helpers.FaceAt"
6527: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
6528: stepName = "doc.RefPlanes.AddParallelByDistance"
6529: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
6530: stepName = "doc.ProfileSets.Add"
6531: ps14 = doc.ProfileSets.Add()
6532: stepName = "ps14.Profiles.Add"
6533: profile15 = ps14.Profiles.Add(plane13)
6534: stepName = "profile15.Holes2d.Add"
6535: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
6536: stepName = "profile15.End"
6537: validation17 = profile15.[End](1)
6538: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
6539: stepName = "profile15.Visible"
6540: profile15.Visible = False
6541: stepName = "doc.HoleDataCollection.Add"
6542: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
6543: stepName = "helpers.BodyVolume"
6544: volume20 = BodyVolume(doc)
6545: stepName = "model.Holes.AddThroughAll"
6546: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
6547: stepName = "helpers.CheckFeature"
6548: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
6549: stepName = "helpers.BasePlane"
6550: plane21 = BasePlane(doc, "XY")
6551: stepName = "helpers.BodyVolume"
6552: volume23 = BodyVolume(doc)
6553: stepName = "model.Patterns.AddByRectangular"
6554: array107 = TypedArray("Hole", New Object() {hole19})
6555: pattern22 = model.Patterns.AddByRectangular(1, array107, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
6556: stepName = "helpers.CheckFeature"
6557: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
6558: stepName = "helpers.BasePlane"
6559: plane24 = BasePlane(doc, "YZ")
6560: stepName = "doc.RefPlanes.AddParallelByDistance"
6561: plane25 = doc.RefPlanes.AddParallelByDistance(plane24, 0.05, PlaneSide(plane24, 0, 2))
6562: stepName = "helpers.BasePlane"
6563: plane26 = BasePlane(doc, "YZ")
6564: stepName = "doc.RefPlanes.AddParallelByDistance"
6565: plane27 = doc.RefPlanes.AddParallelByDistance(plane26, 0.05, PlaneSide(plane26, 0, 2))
6566: stepName = "helpers.BodyVolume"
6567: volume29 = BodyVolume(doc)
6568: stepName = "model.MirrorCopies.Add"
6569: array108 = TypedArray("Object", New Object() {hole19, pattern22})
6570: mirror28 = model.MirrorCopies.Add(plane27, 2, array108)
6571: stepName = "helpers.CheckFeature"
6572: CheckFeature(doc, mirror28, volume29, "change", "model.MirrorCopies.Add", False)
            Case "S13d"
6574: stepName = "helpers.BasePlane"
6575: plane1 = BasePlane(doc, "XY")
6576: stepName = "doc.ProfileSets.Add"
6577: ps2 = doc.ProfileSets.Add()
6578: stepName = "ps2.Profiles.Add"
6579: profile3 = ps2.Profiles.Add(plane1)
6580: stepName = "profile3.Lines2d.AddBy2Points"
6581: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6582: stepName = "profile3.Lines2d.AddBy2Points"
6583: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6584: stepName = "profile3.Lines2d.AddBy2Points"
6585: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6586: stepName = "profile3.Lines2d.AddBy2Points"
6587: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6588: stepName = "profile3.Relations2d.AddKeypoint"
6589: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6590: stepName = "profile3.Relations2d.AddKeypoint"
6591: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6592: stepName = "profile3.Relations2d.AddKeypoint"
6593: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6594: stepName = "profile3.Relations2d.AddKeypoint"
6595: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6596: stepName = "profile3.Relations2d.AddFix"
6597: profile3.Relations2d.AddFix(line4)
6598: stepName = "profile3.Relations2d.AddFix"
6599: profile3.Relations2d.AddFix(line6)
6600: stepName = "profile3.Dimensions.Constraint"
6601: profile3.Dimensions.Constraint = False
6602: stepName = "profile3.Dimensions.AddLength"
6603: dimension8 = profile3.Dimensions.AddLength(line4)
6604: stepName = "profile3.Dimensions.AddLength"
6605: dimension9 = profile3.Dimensions.AddLength(line5)
6606: stepName = "profile3.End"
6607: validation10 = profile3.[End](12)
6608: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6609: stepName = "profile3.Visible"
6610: profile3.Visible = False
6611: stepName = "doc.SetGlobalParameter"
6612: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6613: stepName = "doc.SetGlobalParameter"
6614: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6615: stepName = "doc.SetGlobalParameter"
6616: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6617: stepName = "helpers.BodyVolume"
6618: volume11 = BodyVolume(doc)
6619: stepName = "doc.Models.AddBaseTab"
6620: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6621: stepName = "helpers.CheckFeature"
6622: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6623: stepName = "helpers.FaceAt"
6624: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
6625: stepName = "doc.RefPlanes.AddParallelByDistance"
6626: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
6627: stepName = "doc.ProfileSets.Add"
6628: ps14 = doc.ProfileSets.Add()
6629: stepName = "ps14.Profiles.Add"
6630: profile15 = ps14.Profiles.Add(plane13)
6631: stepName = "profile15.Holes2d.Add"
6632: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
6633: stepName = "profile15.End"
6634: validation17 = profile15.[End](1)
6635: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
6636: stepName = "profile15.Visible"
6637: profile15.Visible = False
6638: stepName = "doc.HoleDataCollection.Add"
6639: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
6640: stepName = "helpers.BodyVolume"
6641: volume20 = BodyVolume(doc)
6642: stepName = "model.Holes.AddThroughAll"
6643: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
6644: stepName = "helpers.CheckFeature"
6645: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
6646: stepName = "helpers.BasePlane"
6647: plane21 = BasePlane(doc, "XY")
6648: stepName = "helpers.BodyVolume"
6649: volume23 = BodyVolume(doc)
6650: stepName = "model.Patterns.AddByRectangular"
6651: array109 = TypedArray("Hole", New Object() {hole19})
6652: pattern22 = model.Patterns.AddByRectangular(1, array109, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
6653: stepName = "helpers.CheckFeature"
6654: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
6655: stepName = "helpers.BasePlane"
6656: plane24 = BasePlane(doc, "YZ")
6657: stepName = "doc.RefPlanes.AddParallelByDistance"
6658: plane25 = doc.RefPlanes.AddParallelByDistance(plane24, 0.05, PlaneSide(plane24, 0, 2))
6659: stepName = "helpers.BasePlane"
6660: plane26 = BasePlane(doc, "YZ")
6661: stepName = "doc.RefPlanes.AddParallelByDistance"
6662: plane27 = doc.RefPlanes.AddParallelByDistance(plane26, 0.05, PlaneSide(plane26, 0, 2))
6663: stepName = "helpers.BodyVolume"
6664: volume29 = BodyVolume(doc)
6665: stepName = "model.MirrorCopies.Add"
6666: array110 = TypedArray("Object", New Object() {hole19, pattern22})
6667: mirror28 = model.MirrorCopies.Add(plane27, 2, array110)
6668: stepName = "helpers.CheckFeature"
6669: CheckFeature(doc, mirror28, volume29, "change", "model.MirrorCopies.Add", False)
6670: stepName = "helpers.MakeFlatPattern"
6671: MakeFlatPattern(doc, model)
            Case "A01a"
6673: stepName = "helpers.Dependency"
6674: filename1 = Dependency("P01a")
6675: stepName = "doc.Occurrences.AddByFilename"
6676: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6677: stepName = "helpers.ClearInitialRelations"
6678: ClearInitialRelations(occurrence2)
6679: stepName = "occurrence2.PutTransform"
6680: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6681: stepName = "doc.Relations3d.AddGround"
6682: ground3 = doc.Relations3d.AddGround(occurrence2)
6683: stepName = "helpers.Dependency"
6684: filename4 = Dependency("P02a")
6685: stepName = "doc.Occurrences.AddByFilename"
6686: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6687: stepName = "helpers.ClearInitialRelations"
6688: ClearInitialRelations(occurrence5)
6689: stepName = "occurrence5.PutTransform"
6690: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6691: stepName = "helpers.CheckAssembly"
6692: CheckAssembly(doc, 2, 1, 0)
            Case "A01b"
6694: stepName = "helpers.Dependency"
6695: filename1 = Dependency("P01a")
6696: stepName = "doc.Occurrences.AddByFilename"
6697: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6698: stepName = "helpers.ClearInitialRelations"
6699: ClearInitialRelations(occurrence2)
6700: stepName = "occurrence2.PutTransform"
6701: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6702: stepName = "doc.Relations3d.AddGround"
6703: ground3 = doc.Relations3d.AddGround(occurrence2)
6704: stepName = "helpers.Dependency"
6705: filename4 = Dependency("P02a")
6706: stepName = "doc.Occurrences.AddByFilename"
6707: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6708: stepName = "helpers.ClearInitialRelations"
6709: ClearInitialRelations(occurrence5)
6710: stepName = "occurrence5.PutTransform"
6711: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6712: stepName = "ground3.Delete"
6713: ground3.Delete()
6714: stepName = "helpers.CheckAssembly"
6715: CheckAssembly(doc, 2, 0, 0)
            Case "A01c"
6717: stepName = "helpers.Dependency"
6718: filename1 = Dependency("P01a")
6719: stepName = "doc.Occurrences.AddByFilename"
6720: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6721: stepName = "helpers.ClearInitialRelations"
6722: ClearInitialRelations(occurrence2)
6723: stepName = "occurrence2.PutTransform"
6724: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6725: stepName = "doc.Relations3d.AddGround"
6726: ground3 = doc.Relations3d.AddGround(occurrence2)
6727: stepName = "helpers.Dependency"
6728: filename4 = Dependency("P02a")
6729: stepName = "doc.Occurrences.AddByFilename"
6730: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6731: stepName = "helpers.ClearInitialRelations"
6732: ClearInitialRelations(occurrence5)
6733: stepName = "occurrence5.PutTransform"
6734: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6735: stepName = "doc.Relations3d.AddGround"
6736: ground6 = doc.Relations3d.AddGround(occurrence5)
6737: stepName = "helpers.CheckAssembly"
6738: CheckAssembly(doc, 2, 2, 0)
            Case "A01d"
6740: stepName = "helpers.Dependency"
6741: filename1 = Dependency("P01a")
6742: stepName = "doc.Occurrences.AddByFilename"
6743: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6744: stepName = "helpers.ClearInitialRelations"
6745: ClearInitialRelations(occurrence2)
6746: stepName = "occurrence2.PutTransform"
6747: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6748: stepName = "doc.Relations3d.AddGround"
6749: ground3 = doc.Relations3d.AddGround(occurrence2)
6750: stepName = "helpers.Dependency"
6751: filename4 = Dependency("P02a")
6752: stepName = "doc.Occurrences.AddByFilename"
6753: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6754: stepName = "helpers.ClearInitialRelations"
6755: ClearInitialRelations(occurrence5)
6756: stepName = "occurrence5.PutTransform"
6757: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6758: stepName = "occurrence5.Visible"
6759: occurrence5.Visible = False
6760: stepName = "helpers.CheckAssembly"
6761: CheckAssembly(doc, 2, 1, 0)
            Case "A01e"
6763: stepName = "helpers.Dependency"
6764: filename1 = Dependency("P01a")
6765: stepName = "doc.Occurrences.AddByFilename"
6766: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6767: stepName = "helpers.ClearInitialRelations"
6768: ClearInitialRelations(occurrence2)
6769: stepName = "occurrence2.PutTransform"
6770: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6771: stepName = "doc.Relations3d.AddGround"
6772: ground3 = doc.Relations3d.AddGround(occurrence2)
6773: stepName = "helpers.Dependency"
6774: filename4 = Dependency("P02a")
6775: stepName = "doc.Occurrences.AddByFilename"
6776: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6777: stepName = "helpers.ClearInitialRelations"
6778: ClearInitialRelations(occurrence5)
6779: stepName = "occurrence5.PutTransform"
6780: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6781: stepName = "helpers.SuppressOccurrence"
6782: SuppressOccurrence(occurrence5, True)
6783: stepName = "helpers.CheckAssembly"
6784: CheckAssembly(doc, 1, 1, 0)
            Case "A02a"
6786: stepName = "helpers.Dependency"
6787: filename1 = Dependency("P01a")
6788: stepName = "doc.Occurrences.AddByFilename"
6789: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6790: stepName = "helpers.ClearInitialRelations"
6791: ClearInitialRelations(occurrence2)
6792: stepName = "occurrence2.PutTransform"
6793: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6794: stepName = "doc.Relations3d.AddGround"
6795: ground3 = doc.Relations3d.AddGround(occurrence2)
6796: stepName = "helpers.Dependency"
6797: filename4 = Dependency("P02a")
6798: stepName = "doc.Occurrences.AddByFilename"
6799: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6800: stepName = "helpers.ClearInitialRelations"
6801: ClearInitialRelations(occurrence5)
6802: stepName = "occurrence5.PutTransform"
6803: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6804: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6805: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6806: stepName = "helpers.FaceAt"
6807: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
6808: stepName = "doc.CreateReference"
6809: reference8 = doc.CreateReference(occurrence5, face7)
6810: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6811: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6812: stepName = "helpers.FaceAt"
6813: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
6814: stepName = "doc.CreateReference"
6815: reference11 = doc.CreateReference(occurrence2, face10)
6816: stepName = "doc.Relations3d.AddPlanar"
6817: array111 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
6818: array112 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
6819: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array111, array112)
6820: stepName = "relation12.FixedOffset"
6821: relation12.FixedOffset = True
6822: stepName = "relation12.Offset"
6823: relation12.Offset = 0.0
6824: stepName = "relation12.NormalsAligned"
6825: relation12.NormalsAligned = False
6826: stepName = "helpers.CheckJoint"
6827: CheckJoint(relation12, "planar", 0.0, 0.0, False)
6828: stepName = "helpers.CheckAssembly"
6829: CheckAssembly(doc, 2, 2, 1)
            Case "A02b"
6831: stepName = "helpers.Dependency"
6832: filename1 = Dependency("P01a")
6833: stepName = "doc.Occurrences.AddByFilename"
6834: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6835: stepName = "helpers.ClearInitialRelations"
6836: ClearInitialRelations(occurrence2)
6837: stepName = "occurrence2.PutTransform"
6838: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6839: stepName = "doc.Relations3d.AddGround"
6840: ground3 = doc.Relations3d.AddGround(occurrence2)
6841: stepName = "helpers.Dependency"
6842: filename4 = Dependency("P02a")
6843: stepName = "doc.Occurrences.AddByFilename"
6844: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6845: stepName = "helpers.ClearInitialRelations"
6846: ClearInitialRelations(occurrence5)
6847: stepName = "occurrence5.PutTransform"
6848: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6849: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6850: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6851: stepName = "helpers.FaceAt"
6852: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
6853: stepName = "doc.CreateReference"
6854: reference8 = doc.CreateReference(occurrence5, face7)
6855: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6856: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6857: stepName = "helpers.FaceAt"
6858: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
6859: stepName = "doc.CreateReference"
6860: reference11 = doc.CreateReference(occurrence2, face10)
6861: stepName = "doc.Relations3d.AddPlanar"
6862: array113 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
6863: array114 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
6864: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array113, array114)
6865: stepName = "relation12.FixedOffset"
6866: relation12.FixedOffset = True
6867: stepName = "relation12.Offset"
6868: relation12.Offset = 0.005
6869: stepName = "relation12.NormalsAligned"
6870: relation12.NormalsAligned = False
6871: stepName = "helpers.CheckJoint"
6872: CheckJoint(relation12, "planar", 0.005, 0.0, False)
6873: stepName = "helpers.CheckAssembly"
6874: CheckAssembly(doc, 2, 2, 1)
            Case "A03a"
6876: stepName = "helpers.Dependency"
6877: filename1 = Dependency("P01a")
6878: stepName = "doc.Occurrences.AddByFilename"
6879: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6880: stepName = "helpers.ClearInitialRelations"
6881: ClearInitialRelations(occurrence2)
6882: stepName = "occurrence2.PutTransform"
6883: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6884: stepName = "doc.Relations3d.AddGround"
6885: ground3 = doc.Relations3d.AddGround(occurrence2)
6886: stepName = "helpers.Dependency"
6887: filename4 = Dependency("P02a")
6888: stepName = "doc.Occurrences.AddByFilename"
6889: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6890: stepName = "helpers.ClearInitialRelations"
6891: ClearInitialRelations(occurrence5)
6892: stepName = "occurrence5.PutTransform"
6893: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6894: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6895: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6896: stepName = "helpers.FaceAt"
6897: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
6898: stepName = "doc.CreateReference"
6899: reference8 = doc.CreateReference(occurrence5, face7)
6900: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6901: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6902: stepName = "helpers.FaceAt"
6903: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
6904: stepName = "doc.CreateReference"
6905: reference11 = doc.CreateReference(occurrence2, face10)
6906: stepName = "doc.Relations3d.AddPlanar"
6907: array115 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
6908: array116 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
6909: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array115, array116)
6910: stepName = "relation12.FixedOffset"
6911: relation12.FixedOffset = True
6912: stepName = "relation12.Offset"
6913: relation12.Offset = 0.0
6914: stepName = "relation12.NormalsAligned"
6915: relation12.NormalsAligned = True
6916: stepName = "helpers.CheckJoint"
6917: CheckJoint(relation12, "planar", 0.0, 0.0, True)
6918: stepName = "helpers.CheckAssembly"
6919: CheckAssembly(doc, 2, 2, 1)
            Case "A03b"
6921: stepName = "helpers.Dependency"
6922: filename1 = Dependency("P01a")
6923: stepName = "doc.Occurrences.AddByFilename"
6924: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6925: stepName = "helpers.ClearInitialRelations"
6926: ClearInitialRelations(occurrence2)
6927: stepName = "occurrence2.PutTransform"
6928: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6929: stepName = "doc.Relations3d.AddGround"
6930: ground3 = doc.Relations3d.AddGround(occurrence2)
6931: stepName = "helpers.Dependency"
6932: filename4 = Dependency("P02a")
6933: stepName = "doc.Occurrences.AddByFilename"
6934: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6935: stepName = "helpers.ClearInitialRelations"
6936: ClearInitialRelations(occurrence5)
6937: stepName = "occurrence5.PutTransform"
6938: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6939: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6940: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6941: stepName = "helpers.FaceAt"
6942: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
6943: stepName = "doc.CreateReference"
6944: reference8 = doc.CreateReference(occurrence5, face7)
6945: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6946: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6947: stepName = "helpers.FaceAt"
6948: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
6949: stepName = "doc.CreateReference"
6950: reference11 = doc.CreateReference(occurrence2, face10)
6951: stepName = "doc.Relations3d.AddPlanar"
6952: array117 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
6953: array118 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
6954: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array117, array118)
6955: stepName = "relation12.FixedOffset"
6956: relation12.FixedOffset = True
6957: stepName = "relation12.Offset"
6958: relation12.Offset = 0.005
6959: stepName = "relation12.NormalsAligned"
6960: relation12.NormalsAligned = True
6961: stepName = "helpers.CheckJoint"
6962: CheckJoint(relation12, "planar", 0.005, 0.0, True)
6963: stepName = "helpers.CheckAssembly"
6964: CheckAssembly(doc, 2, 2, 1)
            Case "A04a"
6966: stepName = "helpers.Dependency"
6967: filename1 = Dependency("P01a")
6968: stepName = "doc.Occurrences.AddByFilename"
6969: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6970: stepName = "helpers.ClearInitialRelations"
6971: ClearInitialRelations(occurrence2)
6972: stepName = "occurrence2.PutTransform"
6973: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6974: stepName = "doc.Relations3d.AddGround"
6975: ground3 = doc.Relations3d.AddGround(occurrence2)
6976: stepName = "helpers.Dependency"
6977: filename4 = Dependency("P02a")
6978: stepName = "doc.Occurrences.AddByFilename"
6979: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6980: stepName = "helpers.ClearInitialRelations"
6981: ClearInitialRelations(occurrence5)
6982: stepName = "occurrence5.PutTransform"
6983: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6984: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6985: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
6986: stepName = "helpers.FaceAt"
6987: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
6988: stepName = "doc.CreateReference"
6989: reference8 = doc.CreateReference(occurrence2, face7)
6990: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6991: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
6992: stepName = "helpers.FaceAt"
6993: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
6994: stepName = "doc.CreateReference"
6995: reference11 = doc.CreateReference(occurrence5, face10)
6996: stepName = "doc.Relations3d.AddAngular"
6997: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, occurrence2, occurrence5, 0.5235987755982988, True, True, True)
6998: stepName = "helpers.CheckJoint"
6999: CheckJoint(relation12, "angular", 0.0, 0.5235987755982988, False)
7000: stepName = "helpers.CheckAssembly"
7001: CheckAssembly(doc, 2, 2, 1)
            Case "A04b"
7003: stepName = "helpers.Dependency"
7004: filename1 = Dependency("P01a")
7005: stepName = "doc.Occurrences.AddByFilename"
7006: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7007: stepName = "helpers.ClearInitialRelations"
7008: ClearInitialRelations(occurrence2)
7009: stepName = "occurrence2.PutTransform"
7010: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7011: stepName = "doc.Relations3d.AddGround"
7012: ground3 = doc.Relations3d.AddGround(occurrence2)
7013: stepName = "helpers.Dependency"
7014: filename4 = Dependency("P02a")
7015: stepName = "doc.Occurrences.AddByFilename"
7016: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7017: stepName = "helpers.ClearInitialRelations"
7018: ClearInitialRelations(occurrence5)
7019: stepName = "occurrence5.PutTransform"
7020: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7021: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7022: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
7023: stepName = "helpers.FaceAt"
7024: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
7025: stepName = "doc.CreateReference"
7026: reference8 = doc.CreateReference(occurrence2, face7)
7027: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7028: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
7029: stepName = "helpers.FaceAt"
7030: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
7031: stepName = "doc.CreateReference"
7032: reference11 = doc.CreateReference(occurrence5, face10)
7033: stepName = "doc.Relations3d.AddAngular"
7034: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, occurrence2, occurrence5, 0.7853981633974483, True, True, True)
7035: stepName = "helpers.CheckJoint"
7036: CheckJoint(relation12, "angular", 0.0, 0.7853981633974483, False)
7037: stepName = "helpers.CheckAssembly"
7038: CheckAssembly(doc, 2, 2, 1)
            Case "A05a"
7040: stepName = "helpers.Dependency"
7041: filename1 = Dependency("P03a")
7042: stepName = "doc.Occurrences.AddByFilename"
7043: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7044: stepName = "helpers.ClearInitialRelations"
7045: ClearInitialRelations(occurrence2)
7046: stepName = "occurrence2.PutTransform"
7047: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7048: stepName = "doc.Relations3d.AddGround"
7049: ground3 = doc.Relations3d.AddGround(occurrence2)
7050: stepName = "helpers.Dependency"
7051: filename4 = Dependency("P16a")
7052: stepName = "doc.Occurrences.AddByFilename"
7053: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7054: stepName = "helpers.ClearInitialRelations"
7055: ClearInitialRelations(occurrence5)
7056: stepName = "occurrence5.PutTransform"
7057: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7058: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7059: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7060: stepName = "helpers.CurvedEdgeAt"
7061: edge7 = CurvedEdgeAt(componentmodel6, 0.0025, 0.0, 0.0, 0, 1, 0)
7062: stepName = "doc.CreateReference"
7063: reference8 = doc.CreateReference(occurrence5, edge7)
7064: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7065: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7066: stepName = "helpers.CurvedEdgeAt"
7067: edge10 = CurvedEdgeAt(componentmodel9, 0.0025, 0.0, 0.01, 0, 1, 0)
7068: stepName = "doc.CreateReference"
7069: reference11 = doc.CreateReference(occurrence2, edge10)
7070: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7071: componentmodel12 = occurrence5.OccurrenceDocument.Models.Item(1)
7072: stepName = "helpers.FaceAt"
7073: face13 = FaceAt(componentmodel12, 0.0025, 0.0, 0.0, 1, 0, 0)
7074: stepName = "doc.CreateReference"
7075: reference14 = doc.CreateReference(occurrence5, face13)
7076: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7077: componentmodel15 = occurrence2.OccurrenceDocument.Models.Item(1)
7078: stepName = "helpers.FaceAt"
7079: face16 = FaceAt(componentmodel15, 0.0025, 0.0, 0.01, -1, 0, 0)
7080: stepName = "doc.CreateReference"
7081: reference17 = doc.CreateReference(occurrence2, face16)
7082: stepName = "doc.Relations3d.AddAxial"
7083: axial18 = doc.Relations3d.AddAxial(reference14, reference17, False)
7084: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7085: componentmodel19 = occurrence5.OccurrenceDocument.Models.Item(1)
7086: stepName = "helpers.FaceAt"
7087: face20 = FaceAt(componentmodel19, 0.0025, 0.0, 0.0, 0, 0, -1)
7088: stepName = "doc.CreateReference"
7089: reference21 = doc.CreateReference(occurrence5, face20)
7090: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7091: componentmodel22 = occurrence2.OccurrenceDocument.Models.Item(1)
7092: stepName = "helpers.FaceAt"
7093: face23 = FaceAt(componentmodel22, 0.0025, 0.0, 0.01, 0, 0, 1)
7094: stepName = "doc.CreateReference"
7095: reference24 = doc.CreateReference(occurrence2, face23)
7096: stepName = "doc.Relations3d.AddPlanar"
7097: array119 = TypedArray("Double", New Object() {0.0025, 0.0, 0.0})
7098: array120 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
7099: relation25 = doc.Relations3d.AddPlanar(reference21, reference24, False, array119, array120)
7100: stepName = "relation25.FixedOffset"
7101: relation25.FixedOffset = True
7102: stepName = "relation25.Offset"
7103: relation25.Offset = 0.0
7104: stepName = "relation25.NormalsAligned"
7105: relation25.NormalsAligned = False
7106: stepName = "helpers.CheckJoint"
7107: CheckJoint(axial18, "axial", 0.0, 0.0, False)
7108: stepName = "helpers.CheckJoint"
7109: CheckJoint(relation25, "planar", 0.0, 0.0, False)
7110: stepName = "helpers.CheckAssembly"
7111: CheckAssembly(doc, 2, 3, 2)
            Case "A05b"
7113: stepName = "helpers.Dependency"
7114: filename1 = Dependency("P03a")
7115: stepName = "doc.Occurrences.AddByFilename"
7116: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7117: stepName = "helpers.ClearInitialRelations"
7118: ClearInitialRelations(occurrence2)
7119: stepName = "occurrence2.PutTransform"
7120: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7121: stepName = "doc.Relations3d.AddGround"
7122: ground3 = doc.Relations3d.AddGround(occurrence2)
7123: stepName = "helpers.Dependency"
7124: filename4 = Dependency("P16a")
7125: stepName = "doc.Occurrences.AddByFilename"
7126: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7127: stepName = "helpers.ClearInitialRelations"
7128: ClearInitialRelations(occurrence5)
7129: stepName = "occurrence5.PutTransform"
7130: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7131: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7132: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7133: stepName = "helpers.CurvedEdgeAt"
7134: edge7 = CurvedEdgeAt(componentmodel6, 0.0025, 0.0, 0.0, 0, 1, 0)
7135: stepName = "doc.CreateReference"
7136: reference8 = doc.CreateReference(occurrence5, edge7)
7137: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7138: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7139: stepName = "helpers.CurvedEdgeAt"
7140: edge10 = CurvedEdgeAt(componentmodel9, 0.0025, 0.0, 0.01, 0, 1, 0)
7141: stepName = "doc.CreateReference"
7142: reference11 = doc.CreateReference(occurrence2, edge10)
7143: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7144: componentmodel12 = occurrence5.OccurrenceDocument.Models.Item(1)
7145: stepName = "helpers.FaceAt"
7146: face13 = FaceAt(componentmodel12, 0.0025, 0.0, 0.0, 1, 0, 0)
7147: stepName = "doc.CreateReference"
7148: reference14 = doc.CreateReference(occurrence5, face13)
7149: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7150: componentmodel15 = occurrence2.OccurrenceDocument.Models.Item(1)
7151: stepName = "helpers.FaceAt"
7152: face16 = FaceAt(componentmodel15, 0.0025, 0.0, 0.01, -1, 0, 0)
7153: stepName = "doc.CreateReference"
7154: reference17 = doc.CreateReference(occurrence2, face16)
7155: stepName = "doc.Relations3d.AddAxial"
7156: axial18 = doc.Relations3d.AddAxial(reference14, reference17, False)
7157: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7158: componentmodel19 = occurrence5.OccurrenceDocument.Models.Item(1)
7159: stepName = "helpers.FaceAt"
7160: face20 = FaceAt(componentmodel19, 0.0025, 0.0, 0.0, 0, 0, -1)
7161: stepName = "doc.CreateReference"
7162: reference21 = doc.CreateReference(occurrence5, face20)
7163: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7164: componentmodel22 = occurrence2.OccurrenceDocument.Models.Item(1)
7165: stepName = "helpers.FaceAt"
7166: face23 = FaceAt(componentmodel22, 0.0025, 0.0, 0.01, 0, 0, 1)
7167: stepName = "doc.CreateReference"
7168: reference24 = doc.CreateReference(occurrence2, face23)
7169: stepName = "doc.Relations3d.AddPlanar"
7170: array121 = TypedArray("Double", New Object() {0.0025, 0.0, 0.0})
7171: array122 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
7172: relation25 = doc.Relations3d.AddPlanar(reference21, reference24, False, array121, array122)
7173: stepName = "relation25.FixedOffset"
7174: relation25.FixedOffset = True
7175: stepName = "relation25.Offset"
7176: relation25.Offset = 0.002
7177: stepName = "relation25.NormalsAligned"
7178: relation25.NormalsAligned = False
7179: stepName = "helpers.CheckJoint"
7180: CheckJoint(axial18, "axial", 0.0, 0.0, False)
7181: stepName = "helpers.CheckJoint"
7182: CheckJoint(relation25, "planar", 0.002, 0.0, False)
7183: stepName = "helpers.CheckAssembly"
7184: CheckAssembly(doc, 2, 3, 2)
            Case "A06a"
7186: stepName = "helpers.Dependency"
7187: filename1 = Dependency("P01a")
7188: stepName = "doc.Occurrences.AddByFilename"
7189: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7190: stepName = "helpers.ClearInitialRelations"
7191: ClearInitialRelations(occurrence2)
7192: stepName = "occurrence2.PutTransform"
7193: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7194: stepName = "doc.Relations3d.AddGround"
7195: ground3 = doc.Relations3d.AddGround(occurrence2)
7196: stepName = "helpers.Dependency"
7197: filename4 = Dependency("P16a")
7198: stepName = "doc.Occurrences.AddByFilename"
7199: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7200: stepName = "helpers.ClearInitialRelations"
7201: ClearInitialRelations(occurrence5)
7202: stepName = "occurrence5.PutTransform"
7203: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7204: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7205: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7206: stepName = "helpers.FaceAt"
7207: face7 = FaceAt(componentmodel6, 0.0025, 0.0, 0.01, 1, 0, 0)
7208: stepName = "doc.CreateReference"
7209: reference8 = doc.CreateReference(occurrence5, face7)
7210: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7211: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7212: stepName = "helpers.FaceAt"
7213: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
7214: stepName = "doc.CreateReference"
7215: reference11 = doc.CreateReference(occurrence2, face10)
7216: stepName = "doc.Relations3d.AddTangent"
7217: array123 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
7218: array124 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
7219: relation12 = doc.Relations3d.AddTangent(reference8, reference11, array123, array124, 0.0, True)
7220: stepName = "helpers.CheckJoint"
7221: CheckJoint(relation12, "tangent", 0.0, 0.0, False)
7222: stepName = "helpers.CheckAssembly"
7223: CheckAssembly(doc, 2, 2, 1)
            Case "A06b"
7225: stepName = "helpers.Dependency"
7226: filename1 = Dependency("P01a")
7227: stepName = "doc.Occurrences.AddByFilename"
7228: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7229: stepName = "helpers.ClearInitialRelations"
7230: ClearInitialRelations(occurrence2)
7231: stepName = "occurrence2.PutTransform"
7232: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7233: stepName = "doc.Relations3d.AddGround"
7234: ground3 = doc.Relations3d.AddGround(occurrence2)
7235: stepName = "helpers.Dependency"
7236: filename4 = Dependency("P16a")
7237: stepName = "doc.Occurrences.AddByFilename"
7238: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7239: stepName = "helpers.ClearInitialRelations"
7240: ClearInitialRelations(occurrence5)
7241: stepName = "occurrence5.PutTransform"
7242: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7243: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7244: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7245: stepName = "helpers.FaceAt"
7246: face7 = FaceAt(componentmodel6, 0.0025, 0.0, 0.01, 1, 0, 0)
7247: stepName = "doc.CreateReference"
7248: reference8 = doc.CreateReference(occurrence5, face7)
7249: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7250: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7251: stepName = "helpers.FaceAt"
7252: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
7253: stepName = "doc.CreateReference"
7254: reference11 = doc.CreateReference(occurrence2, face10)
7255: stepName = "doc.Relations3d.AddTangent"
7256: array125 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
7257: array126 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
7258: relation12 = doc.Relations3d.AddTangent(reference8, reference11, array125, array126, 0.0, False)
7259: stepName = "helpers.CheckJoint"
7260: CheckJoint(relation12, "tangent", 0.0, 0.0, False)
7261: stepName = "helpers.CheckAssembly"
7262: CheckAssembly(doc, 2, 2, 1)
            Case "A07a"
7264: stepName = "helpers.Dependency"
7265: filename1 = Dependency("P01a")
7266: stepName = "doc.Occurrences.AddByFilename"
7267: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7268: stepName = "helpers.ClearInitialRelations"
7269: ClearInitialRelations(occurrence2)
7270: stepName = "occurrence2.PutTransform"
7271: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7272: stepName = "doc.Relations3d.AddGround"
7273: ground3 = doc.Relations3d.AddGround(occurrence2)
7274: stepName = "helpers.Dependency"
7275: filename4 = Dependency("P02a")
7276: stepName = "doc.Occurrences.AddByFilename"
7277: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7278: stepName = "helpers.ClearInitialRelations"
7279: ClearInitialRelations(occurrence5)
7280: stepName = "occurrence5.PutTransform"
7281: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7282: stepName = "helpers.CheckAssembly"
7283: CheckAssembly(doc, 2, 1, 0)
            Case "A07b"
7285: stepName = "helpers.Dependency"
7286: filename1 = Dependency("P01a")
7287: stepName = "doc.Occurrences.AddByFilename"
7288: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7289: stepName = "helpers.ClearInitialRelations"
7290: ClearInitialRelations(occurrence2)
7291: stepName = "occurrence2.PutTransform"
7292: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7293: stepName = "doc.Relations3d.AddGround"
7294: ground3 = doc.Relations3d.AddGround(occurrence2)
7295: stepName = "helpers.Dependency"
7296: filename4 = Dependency("P02a")
7297: stepName = "doc.Occurrences.AddByFilename"
7298: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7299: stepName = "helpers.ClearInitialRelations"
7300: ClearInitialRelations(occurrence5)
7301: stepName = "occurrence5.PutTransform"
7302: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7303: stepName = "helpers.CheckAssembly"
7304: CheckAssembly(doc, 2, 1, 0)
            Case "A08a"
7306: stepName = "helpers.Dependency"
7307: filename1 = Dependency("P01a")
7308: stepName = "doc.Occurrences.AddByFilename"
7309: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7310: stepName = "helpers.ClearInitialRelations"
7311: ClearInitialRelations(occurrence2)
7312: stepName = "occurrence2.PutTransform"
7313: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7314: stepName = "doc.Relations3d.AddGround"
7315: ground3 = doc.Relations3d.AddGround(occurrence2)
7316: stepName = "helpers.Dependency"
7317: filename4 = Dependency("P02a")
7318: stepName = "doc.Occurrences.AddByFilename"
7319: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7320: stepName = "helpers.ClearInitialRelations"
7321: ClearInitialRelations(occurrence5)
7322: stepName = "occurrence5.PutTransform"
7323: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7324: stepName = "helpers.AssemblyState"
7325: array127 = TypedArray("Occurrence", New Object() {occurrence5})
7326: AssemblyState(doc, array127, "second", "master", True)
7327: stepName = "helpers.CheckAssembly"
7328: CheckAssembly(doc, 2, 1, 0)
            Case "A08b"
7330: stepName = "helpers.Dependency"
7331: filename1 = Dependency("P01a")
7332: stepName = "doc.Occurrences.AddByFilename"
7333: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7334: stepName = "helpers.ClearInitialRelations"
7335: ClearInitialRelations(occurrence2)
7336: stepName = "occurrence2.PutTransform"
7337: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7338: stepName = "doc.Relations3d.AddGround"
7339: ground3 = doc.Relations3d.AddGround(occurrence2)
7340: stepName = "helpers.Dependency"
7341: filename4 = Dependency("P02a")
7342: stepName = "doc.Occurrences.AddByFilename"
7343: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7344: stepName = "helpers.ClearInitialRelations"
7345: ClearInitialRelations(occurrence5)
7346: stepName = "occurrence5.PutTransform"
7347: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7348: stepName = "helpers.AssemblyState"
7349: array128 = TypedArray("Occurrence", New Object() {occurrence5})
7350: AssemblyState(doc, array128, "second", "second", True)
7351: stepName = "helpers.CheckAssembly"
7352: CheckAssembly(doc, 1, 1, 0)
            Case "A09a"
7354: stepName = "helpers.Dependency"
7355: filename1 = Dependency("P01a")
7356: stepName = "doc.Occurrences.AddByFilename"
7357: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7358: stepName = "helpers.ClearInitialRelations"
7359: ClearInitialRelations(occurrence2)
7360: stepName = "occurrence2.PutTransform"
7361: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7362: stepName = "doc.Relations3d.AddGround"
7363: ground3 = doc.Relations3d.AddGround(occurrence2)
7364: stepName = "helpers.Dependency"
7365: filename4 = Dependency("P02a")
7366: stepName = "doc.Occurrences.AddByFilename"
7367: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7368: stepName = "helpers.ClearInitialRelations"
7369: ClearInitialRelations(occurrence5)
7370: stepName = "occurrence5.PutTransform"
7371: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7372: stepName = "helpers.AssemblyState"
7373: array129 = TypedArray("Occurrence", New Object() {occurrence5})
7374: AssemblyState(doc, array129, "View1", "Default", False)
7375: stepName = "helpers.CheckAssembly"
7376: CheckAssembly(doc, 2, 1, 0)
            Case "A09b"
7378: stepName = "helpers.Dependency"
7379: filename1 = Dependency("P01a")
7380: stepName = "doc.Occurrences.AddByFilename"
7381: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7382: stepName = "helpers.ClearInitialRelations"
7383: ClearInitialRelations(occurrence2)
7384: stepName = "occurrence2.PutTransform"
7385: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7386: stepName = "doc.Relations3d.AddGround"
7387: ground3 = doc.Relations3d.AddGround(occurrence2)
7388: stepName = "helpers.Dependency"
7389: filename4 = Dependency("P02a")
7390: stepName = "doc.Occurrences.AddByFilename"
7391: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7392: stepName = "helpers.ClearInitialRelations"
7393: ClearInitialRelations(occurrence5)
7394: stepName = "occurrence5.PutTransform"
7395: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7396: stepName = "helpers.AssemblyState"
7397: array130 = TypedArray("Occurrence", New Object() {occurrence5})
7398: AssemblyState(doc, array130, "View1", "View1", False)
7399: stepName = "helpers.CheckAssembly"
7400: CheckAssembly(doc, 2, 1, 0)
            Case "A10a"
7402: stepName = "helpers.Dependency"
7403: filename1 = Dependency("P01a")
7404: stepName = "doc.Occurrences.AddByFilename"
7405: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7406: stepName = "helpers.ClearInitialRelations"
7407: ClearInitialRelations(occurrence2)
7408: stepName = "occurrence2.PutTransform"
7409: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7410: stepName = "doc.Relations3d.AddGround"
7411: ground3 = doc.Relations3d.AddGround(occurrence2)
7412: stepName = "helpers.Dependency"
7413: filename4 = Dependency("P02a")
7414: stepName = "doc.Occurrences.AddByFilename"
7415: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7416: stepName = "helpers.ClearInitialRelations"
7417: ClearInitialRelations(occurrence5)
7418: stepName = "occurrence5.PutTransform"
7419: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7420: stepName = "helpers.ApplyAppearance"
7421: ApplyAppearance(doc, occurrence2, "blue", "occurrence")
7422: stepName = "helpers.CheckAssembly"
7423: CheckAssembly(doc, 2, 1, 0)
            Case "A10b"
7425: stepName = "helpers.Dependency"
7426: filename1 = Dependency("P01a")
7427: stepName = "doc.Occurrences.AddByFilename"
7428: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7429: stepName = "helpers.ClearInitialRelations"
7430: ClearInitialRelations(occurrence2)
7431: stepName = "occurrence2.PutTransform"
7432: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7433: stepName = "doc.Relations3d.AddGround"
7434: ground3 = doc.Relations3d.AddGround(occurrence2)
7435: stepName = "helpers.Dependency"
7436: filename4 = Dependency("P02a")
7437: stepName = "doc.Occurrences.AddByFilename"
7438: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7439: stepName = "helpers.ClearInitialRelations"
7440: ClearInitialRelations(occurrence5)
7441: stepName = "occurrence5.PutTransform"
7442: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7443: stepName = "helpers.ApplyAppearance"
7444: ApplyAppearance(doc, occurrence2, "green", "occurrence")
7445: stepName = "helpers.CheckAssembly"
7446: CheckAssembly(doc, 2, 1, 0)
            Case "S08a"
7448: stepName = "helpers.BasePlane"
7449: plane1 = BasePlane(doc, "XZ")
7450: stepName = "doc.ProfileSets.Add"
7451: ps2 = doc.ProfileSets.Add()
7452: stepName = "ps2.Profiles.Add"
7453: profile3 = ps2.Profiles.Add(plane1)
7454: stepName = "profile3.Lines2d.AddBy2Points"
7455: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
7456: stepName = "profile3.Dimensions.Constraint"
7457: profile3.Dimensions.Constraint = False
7458: stepName = "profile3.Dimensions.AddLength"
7459: dimension5 = profile3.Dimensions.AddLength(line4)
7460: stepName = "profile3.Lines2d.AddBy2Points"
7461: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.03, 0), Coordinate(profile3, 0.05, 0.0, 0.03, 1))
7462: stepName = "profile3.Dimensions.Constraint"
7463: profile3.Dimensions.Constraint = False
7464: stepName = "profile3.Dimensions.AddLength"
7465: dimension7 = profile3.Dimensions.AddLength(line6)
7466: stepName = "profile3.Relations2d.AddKeypoint"
7467: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
7468: stepName = "profile3.Relations2d.AddFix"
7469: profile3.Relations2d.AddFix(line4)
7470: stepName = "profile3.End"
7471: validation8 = profile3.[End](12)
7472: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
7473: stepName = "profile3.Visible"
7474: profile3.Visible = False
7475: stepName = "doc.SetGlobalParameter"
7476: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7477: stepName = "doc.SetGlobalParameter"
7478: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7479: stepName = "doc.SetGlobalParameter"
7480: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7481: stepName = "helpers.BodyVolume"
7482: volume9 = BodyVolume(doc)
7483: stepName = "doc.Models.AddBaseContourFlange"
7484: model = InvokeTyped(doc.Models, "Models", "AddBaseContourFlange", New Object() {profile3, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igFinite"), ApiConstant("FeaturePropertyConstants", "igLeft"), 0.04, 0.001, 0.44, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7485: stepName = "helpers.CheckFeature"
7486: CheckFeature(doc, model, volume9, "add", "doc.Models.AddBaseContourFlange", True)
7487: stepName = "doc.Models.Item"
7488: model = doc.Models.Item(1)
7489: stepName = "helpers.CheckContourBase"
7490: CheckContourBase(doc, model, 0.05, 0.03, 0.04, 0.002, 0.001)
            Case "S08b"
7492: stepName = "helpers.BasePlane"
7493: plane1 = BasePlane(doc, "XZ")
7494: stepName = "doc.ProfileSets.Add"
7495: ps2 = doc.ProfileSets.Add()
7496: stepName = "ps2.Profiles.Add"
7497: profile3 = ps2.Profiles.Add(plane1)
7498: stepName = "profile3.Lines2d.AddBy2Points"
7499: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
7500: stepName = "profile3.Dimensions.Constraint"
7501: profile3.Dimensions.Constraint = False
7502: stepName = "profile3.Dimensions.AddLength"
7503: dimension5 = profile3.Dimensions.AddLength(line4)
7504: stepName = "profile3.Lines2d.AddBy2Points"
7505: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.03, 0), Coordinate(profile3, 0.05, 0.0, 0.03, 1))
7506: stepName = "profile3.Dimensions.Constraint"
7507: profile3.Dimensions.Constraint = False
7508: stepName = "profile3.Dimensions.AddLength"
7509: dimension7 = profile3.Dimensions.AddLength(line6)
7510: stepName = "profile3.Relations2d.AddKeypoint"
7511: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
7512: stepName = "profile3.Relations2d.AddFix"
7513: profile3.Relations2d.AddFix(line4)
7514: stepName = "profile3.End"
7515: validation8 = profile3.[End](12)
7516: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
7517: stepName = "profile3.Visible"
7518: profile3.Visible = False
7519: stepName = "doc.SetGlobalParameter"
7520: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7521: stepName = "doc.SetGlobalParameter"
7522: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7523: stepName = "doc.SetGlobalParameter"
7524: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7525: stepName = "helpers.BodyVolume"
7526: volume9 = BodyVolume(doc)
7527: stepName = "doc.Models.AddBaseContourFlange"
7528: model = InvokeTyped(doc.Models, "Models", "AddBaseContourFlange", New Object() {profile3, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igFinite"), ApiConstant("FeaturePropertyConstants", "igLeft"), 0.05, 0.001, 0.44, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7529: stepName = "helpers.CheckFeature"
7530: CheckFeature(doc, model, volume9, "add", "doc.Models.AddBaseContourFlange", True)
7531: stepName = "doc.Models.Item"
7532: model = doc.Models.Item(1)
7533: stepName = "helpers.CheckContourBase"
7534: CheckContourBase(doc, model, 0.05, 0.03, 0.05, 0.002, 0.001)
            Case "S11a"
7536: stepName = "helpers.BasePlane"
7537: plane1 = BasePlane(doc, "XY")
7538: stepName = "doc.ProfileSets.Add"
7539: ps2 = doc.ProfileSets.Add()
7540: stepName = "ps2.Profiles.Add"
7541: profile3 = ps2.Profiles.Add(plane1)
7542: stepName = "profile3.Lines2d.AddBy2Points"
7543: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7544: stepName = "profile3.Lines2d.AddBy2Points"
7545: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7546: stepName = "profile3.Lines2d.AddBy2Points"
7547: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7548: stepName = "profile3.Lines2d.AddBy2Points"
7549: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7550: stepName = "profile3.Relations2d.AddKeypoint"
7551: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7552: stepName = "profile3.Relations2d.AddKeypoint"
7553: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7554: stepName = "profile3.Relations2d.AddKeypoint"
7555: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7556: stepName = "profile3.Relations2d.AddKeypoint"
7557: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7558: stepName = "profile3.Relations2d.AddFix"
7559: profile3.Relations2d.AddFix(line4)
7560: stepName = "profile3.Relations2d.AddFix"
7561: profile3.Relations2d.AddFix(line6)
7562: stepName = "profile3.Dimensions.Constraint"
7563: profile3.Dimensions.Constraint = False
7564: stepName = "profile3.Dimensions.AddLength"
7565: dimension8 = profile3.Dimensions.AddLength(line4)
7566: stepName = "profile3.Dimensions.AddLength"
7567: dimension9 = profile3.Dimensions.AddLength(line5)
7568: stepName = "profile3.End"
7569: validation10 = profile3.[End](12)
7570: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7571: stepName = "profile3.Visible"
7572: profile3.Visible = False
7573: stepName = "doc.SetGlobalParameter"
7574: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7575: stepName = "doc.SetGlobalParameter"
7576: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7577: stepName = "doc.SetGlobalParameter"
7578: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7579: stepName = "helpers.BodyVolume"
7580: volume11 = BodyVolume(doc)
7581: stepName = "doc.Models.AddBaseTab"
7582: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7583: stepName = "helpers.CheckFeature"
7584: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7585: stepName = "helpers.EdgeAt"
7586: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
7587: stepName = "helpers.FlangeDiagnostic"
7588: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
7589: stepName = "helpers.BodyVolume"
7590: volume15 = BodyVolume(doc)
7591: stepName = "model.MultiEdgeFlanges.Add"
7592: array131 = TypedArray("Object", New Object() {edge12})
7593: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array131, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7594: stepName = "helpers.CheckFeature"
7595: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
7596: stepName = "helpers.FaceAt"
7597: face17 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
7598: stepName = "helpers.BendFace"
7599: bend18 = BendFace(model)
7600: stepName = "helpers.BodyVolume"
7601: volume19 = BodyVolume(doc)
7602: stepName = "model.Unbends.Add"
7603: unbend16 = InvokeTyped(model.Unbends, "Unbends", "Add", New Object() {face17, bend18})
7604: stepName = "helpers.CheckFeature"
7605: CheckFeature(doc, unbend16, volume19, "change", "model.Unbends.Add", False)
            Case "S14a"
7607: stepName = "helpers.BasePlane"
7608: plane1 = BasePlane(doc, "XY")
7609: stepName = "doc.ProfileSets.Add"
7610: ps2 = doc.ProfileSets.Add()
7611: stepName = "ps2.Profiles.Add"
7612: profile3 = ps2.Profiles.Add(plane1)
7613: stepName = "profile3.Lines2d.AddBy2Points"
7614: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7615: stepName = "profile3.Lines2d.AddBy2Points"
7616: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7617: stepName = "profile3.Lines2d.AddBy2Points"
7618: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7619: stepName = "profile3.Lines2d.AddBy2Points"
7620: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7621: stepName = "profile3.Relations2d.AddKeypoint"
7622: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7623: stepName = "profile3.Relations2d.AddKeypoint"
7624: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7625: stepName = "profile3.Relations2d.AddKeypoint"
7626: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7627: stepName = "profile3.Relations2d.AddKeypoint"
7628: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7629: stepName = "profile3.Relations2d.AddFix"
7630: profile3.Relations2d.AddFix(line4)
7631: stepName = "profile3.Relations2d.AddFix"
7632: profile3.Relations2d.AddFix(line6)
7633: stepName = "profile3.Dimensions.Constraint"
7634: profile3.Dimensions.Constraint = False
7635: stepName = "profile3.Dimensions.AddLength"
7636: dimension8 = profile3.Dimensions.AddLength(line4)
7637: stepName = "profile3.Dimensions.AddLength"
7638: dimension9 = profile3.Dimensions.AddLength(line5)
7639: stepName = "profile3.End"
7640: validation10 = profile3.[End](12)
7641: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7642: stepName = "profile3.Visible"
7643: profile3.Visible = False
7644: stepName = "doc.SetGlobalParameter"
7645: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7646: stepName = "doc.SetGlobalParameter"
7647: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7648: stepName = "doc.SetGlobalParameter"
7649: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7650: stepName = "helpers.BodyVolume"
7651: volume11 = BodyVolume(doc)
7652: stepName = "doc.Models.AddBaseTab"
7653: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7654: stepName = "helpers.CheckFeature"
7655: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7656: stepName = "helpers.EdgeAt"
7657: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
7658: stepName = "helpers.FlangeDiagnostic"
7659: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
7660: stepName = "helpers.BodyVolume"
7661: volume15 = BodyVolume(doc)
7662: stepName = "model.MultiEdgeFlanges.Add"
7663: array132 = TypedArray("Object", New Object() {edge12})
7664: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array132, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7665: stepName = "helpers.CheckFeature"
7666: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
7667: stepName = "helpers.BasePlane"
7668: plane16 = BasePlane(doc, "XZ")
7669: stepName = "doc.RefPlanes.AddParallelByDistance"
7670: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 1, 2))
7671: stepName = "helpers.BasePlane"
7672: plane18 = BasePlane(doc, "XZ")
7673: stepName = "doc.RefPlanes.AddParallelByDistance"
7674: plane19 = doc.RefPlanes.AddParallelByDistance(plane18, 0.03, PlaneSide(plane18, 1, 2))
7675: stepName = "helpers.BodyVolume"
7676: volume21 = BodyVolume(doc)
7677: stepName = "model.MirrorCopies.Add"
7678: array133 = TypedArray("MultiEdgeFlange", New Object() {flange14})
7679: mirror20 = model.MirrorCopies.Add(plane19, 1, array133)
7680: stepName = "helpers.CheckFeature"
7681: CheckFeature(doc, mirror20, volume21, "change", "model.MirrorCopies.Add", False)
            Case "S15a"
7683: stepName = "helpers.BasePlane"
7684: plane1 = BasePlane(doc, "XY")
7685: stepName = "doc.ProfileSets.Add"
7686: ps2 = doc.ProfileSets.Add()
7687: stepName = "ps2.Profiles.Add"
7688: profile3 = ps2.Profiles.Add(plane1)
7689: stepName = "profile3.Lines2d.AddBy2Points"
7690: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7691: stepName = "profile3.Lines2d.AddBy2Points"
7692: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7693: stepName = "profile3.Lines2d.AddBy2Points"
7694: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7695: stepName = "profile3.Lines2d.AddBy2Points"
7696: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7697: stepName = "profile3.Relations2d.AddKeypoint"
7698: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7699: stepName = "profile3.Relations2d.AddKeypoint"
7700: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7701: stepName = "profile3.Relations2d.AddKeypoint"
7702: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7703: stepName = "profile3.Relations2d.AddKeypoint"
7704: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7705: stepName = "profile3.Relations2d.AddFix"
7706: profile3.Relations2d.AddFix(line4)
7707: stepName = "profile3.Relations2d.AddFix"
7708: profile3.Relations2d.AddFix(line6)
7709: stepName = "profile3.Dimensions.Constraint"
7710: profile3.Dimensions.Constraint = False
7711: stepName = "profile3.Dimensions.AddLength"
7712: dimension8 = profile3.Dimensions.AddLength(line4)
7713: stepName = "profile3.Dimensions.AddLength"
7714: dimension9 = profile3.Dimensions.AddLength(line5)
7715: stepName = "profile3.End"
7716: validation10 = profile3.[End](12)
7717: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7718: stepName = "profile3.Visible"
7719: profile3.Visible = False
7720: stepName = "doc.SetGlobalParameter"
7721: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7722: stepName = "doc.SetGlobalParameter"
7723: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7724: stepName = "doc.SetGlobalParameter"
7725: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7726: stepName = "helpers.BodyVolume"
7727: volume11 = BodyVolume(doc)
7728: stepName = "doc.Models.AddBaseTab"
7729: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7730: stepName = "helpers.CheckFeature"
7731: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7732: stepName = "helpers.EdgeAt"
7733: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
7734: stepName = "helpers.EdgeAt"
7735: edge13 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
7736: stepName = "helpers.BodyVolume"
7737: volume15 = BodyVolume(doc)
7738: stepName = "model.Rounds.Add"
7739: array134 = TypedArray("Edge", New Object() {edge12, edge13})
7740: array135 = TypedArray("Double", New Object() {0.003, 0.003})
7741: round14 = model.Rounds.Add(2, array134, array135)
7742: stepName = "helpers.CheckFeature"
7743: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "S15b"
7745: stepName = "helpers.BasePlane"
7746: plane1 = BasePlane(doc, "XY")
7747: stepName = "doc.ProfileSets.Add"
7748: ps2 = doc.ProfileSets.Add()
7749: stepName = "ps2.Profiles.Add"
7750: profile3 = ps2.Profiles.Add(plane1)
7751: stepName = "profile3.Lines2d.AddBy2Points"
7752: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7753: stepName = "profile3.Lines2d.AddBy2Points"
7754: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7755: stepName = "profile3.Lines2d.AddBy2Points"
7756: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7757: stepName = "profile3.Lines2d.AddBy2Points"
7758: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7759: stepName = "profile3.Relations2d.AddKeypoint"
7760: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7761: stepName = "profile3.Relations2d.AddKeypoint"
7762: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7763: stepName = "profile3.Relations2d.AddKeypoint"
7764: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7765: stepName = "profile3.Relations2d.AddKeypoint"
7766: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7767: stepName = "profile3.Relations2d.AddFix"
7768: profile3.Relations2d.AddFix(line4)
7769: stepName = "profile3.Relations2d.AddFix"
7770: profile3.Relations2d.AddFix(line6)
7771: stepName = "profile3.Dimensions.Constraint"
7772: profile3.Dimensions.Constraint = False
7773: stepName = "profile3.Dimensions.AddLength"
7774: dimension8 = profile3.Dimensions.AddLength(line4)
7775: stepName = "profile3.Dimensions.AddLength"
7776: dimension9 = profile3.Dimensions.AddLength(line5)
7777: stepName = "profile3.End"
7778: validation10 = profile3.[End](12)
7779: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7780: stepName = "profile3.Visible"
7781: profile3.Visible = False
7782: stepName = "doc.SetGlobalParameter"
7783: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7784: stepName = "doc.SetGlobalParameter"
7785: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7786: stepName = "doc.SetGlobalParameter"
7787: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7788: stepName = "helpers.BodyVolume"
7789: volume11 = BodyVolume(doc)
7790: stepName = "doc.Models.AddBaseTab"
7791: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7792: stepName = "helpers.CheckFeature"
7793: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7794: stepName = "helpers.EdgeAt"
7795: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
7796: stepName = "helpers.EdgeAt"
7797: edge13 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
7798: stepName = "helpers.BodyVolume"
7799: volume15 = BodyVolume(doc)
7800: stepName = "model.Rounds.Add"
7801: array136 = TypedArray("Edge", New Object() {edge12, edge13})
7802: array137 = TypedArray("Double", New Object() {0.003, 0.003})
7803: round14 = model.Rounds.Add(2, array136, array137)
7804: stepName = "helpers.CheckFeature"
7805: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
7806: stepName = "helpers.FaceAt"
7807: face16 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
7808: stepName = "doc.RefPlanes.AddParallelByDistance"
7809: plane17 = doc.RefPlanes.AddParallelByDistance(face16, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7810: stepName = "doc.ProfileSets.Add"
7811: ps18 = doc.ProfileSets.Add()
7812: stepName = "ps18.Profiles.Add"
7813: profile19 = ps18.Profiles.Add(plane17)
7814: stepName = "profile19.Lines2d.AddBy2Points"
7815: line20 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, -0.005, 0.05, 0.002, 0), Coordinate(profile19, -0.005, 0.05, 0.002, 1), Coordinate(profile19, 0.01, 0.05, 0.002, 0), Coordinate(profile19, 0.01, 0.05, 0.002, 1))
7816: stepName = "profile19.Lines2d.AddBy2Points"
7817: line21 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, 0.01, 0.05, 0.002, 0), Coordinate(profile19, 0.01, 0.05, 0.002, 1), Coordinate(profile19, 0.01, 0.065, 0.002, 0), Coordinate(profile19, 0.01, 0.065, 0.002, 1))
7818: stepName = "profile19.Lines2d.AddBy2Points"
7819: line22 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, 0.01, 0.065, 0.002, 0), Coordinate(profile19, 0.01, 0.065, 0.002, 1), Coordinate(profile19, -0.005, 0.065, 0.002, 0), Coordinate(profile19, -0.005, 0.065, 0.002, 1))
7820: stepName = "profile19.Lines2d.AddBy2Points"
7821: line23 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, -0.005, 0.065, 0.002, 0), Coordinate(profile19, -0.005, 0.065, 0.002, 1), Coordinate(profile19, -0.005, 0.05, 0.002, 0), Coordinate(profile19, -0.005, 0.05, 0.002, 1))
7822: stepName = "profile19.Relations2d.AddKeypoint"
7823: profile19.Relations2d.AddKeypoint(line20, 1, line21, 0)
7824: stepName = "profile19.Relations2d.AddKeypoint"
7825: profile19.Relations2d.AddKeypoint(line21, 1, line22, 0)
7826: stepName = "profile19.Relations2d.AddKeypoint"
7827: profile19.Relations2d.AddKeypoint(line22, 1, line23, 0)
7828: stepName = "profile19.Relations2d.AddKeypoint"
7829: profile19.Relations2d.AddKeypoint(line23, 1, line20, 0)
7830: stepName = "profile19.Relations2d.AddFix"
7831: profile19.Relations2d.AddFix(line20)
7832: stepName = "profile19.Relations2d.AddFix"
7833: profile19.Relations2d.AddFix(line22)
7834: stepName = "profile19.Dimensions.Constraint"
7835: profile19.Dimensions.Constraint = False
7836: stepName = "profile19.Dimensions.AddLength"
7837: dimension24 = profile19.Dimensions.AddLength(line20)
7838: stepName = "profile19.Dimensions.AddLength"
7839: dimension25 = profile19.Dimensions.AddLength(line21)
7840: stepName = "profile19.End"
7841: validation26 = profile19.[End](12)
7842: If CInt(validation26) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation26))
7843: stepName = "profile19.Visible"
7844: profile19.Visible = False
7845: stepName = "helpers.BodyVolume"
7846: volume28 = BodyVolume(doc)
7847: stepName = "model.ExtrudedCutouts.AddThroughAll"
7848: feature27 = model.ExtrudedCutouts.AddThroughAll(profile19, 1, PlaneSide(plane17, 2, 1))
7849: stepName = "helpers.CheckFeature"
7850: CheckFeature(doc, feature27, volume28, "change", "model.ExtrudedCutouts.AddThroughAll", False)
            Case "X01a"
7852: stepName = "helpers.BasePlane"
7853: plane1 = BasePlane(doc, "XY")
7854: stepName = "doc.ProfileSets.Add"
7855: ps2 = doc.ProfileSets.Add()
7856: stepName = "ps2.Profiles.Add"
7857: profile3 = ps2.Profiles.Add(plane1)
7858: stepName = "profile3.Lines2d.AddBy2Points"
7859: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
7860: stepName = "profile3.Lines2d.AddBy2Points"
7861: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
7862: stepName = "profile3.Lines2d.AddBy2Points"
7863: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1))
7864: stepName = "profile3.Lines2d.AddBy2Points"
7865: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7866: stepName = "profile3.Relations2d.AddKeypoint"
7867: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7868: stepName = "profile3.Relations2d.AddKeypoint"
7869: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7870: stepName = "profile3.Relations2d.AddKeypoint"
7871: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7872: stepName = "profile3.Relations2d.AddKeypoint"
7873: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7874: stepName = "profile3.Relations2d.AddFix"
7875: profile3.Relations2d.AddFix(line4)
7876: stepName = "profile3.Relations2d.AddFix"
7877: profile3.Relations2d.AddFix(line6)
7878: stepName = "profile3.Dimensions.Constraint"
7879: profile3.Dimensions.Constraint = False
7880: stepName = "profile3.Dimensions.AddLength"
7881: dimension8 = profile3.Dimensions.AddLength(line4)
7882: stepName = "profile3.Dimensions.AddLength"
7883: dimension9 = profile3.Dimensions.AddLength(line5)
7884: stepName = "profile3.Lines2d.AddBy2Points"
7885: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
7886: stepName = "profile3.Lines2d.AddBy2Points"
7887: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
7888: stepName = "profile3.Lines2d.AddBy2Points"
7889: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
7890: stepName = "profile3.Lines2d.AddBy2Points"
7891: line13 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
7892: stepName = "profile3.Relations2d.AddKeypoint"
7893: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
7894: stepName = "profile3.Relations2d.AddKeypoint"
7895: profile3.Relations2d.AddKeypoint(line11, 1, line12, 0)
7896: stepName = "profile3.Relations2d.AddKeypoint"
7897: profile3.Relations2d.AddKeypoint(line12, 1, line13, 0)
7898: stepName = "profile3.Relations2d.AddKeypoint"
7899: profile3.Relations2d.AddKeypoint(line13, 1, line10, 0)
7900: stepName = "profile3.Relations2d.AddFix"
7901: profile3.Relations2d.AddFix(line10)
7902: stepName = "profile3.Relations2d.AddFix"
7903: profile3.Relations2d.AddFix(line12)
7904: stepName = "profile3.Dimensions.Constraint"
7905: profile3.Dimensions.Constraint = False
7906: stepName = "profile3.Dimensions.AddLength"
7907: dimension14 = profile3.Dimensions.AddLength(line10)
7908: stepName = "profile3.Dimensions.AddLength"
7909: dimension15 = profile3.Dimensions.AddLength(line11)
7910: stepName = "profile3.End"
7911: validation16 = profile3.[End](1)
7912: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
7913: stepName = "profile3.Visible"
7914: profile3.Visible = False
7915: stepName = "helpers.BodyVolume"
7916: volume17 = BodyVolume(doc)
7917: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7918: array138 = TypedArray("Profile", New Object() {profile3})
7919: model = doc.Models.AddFiniteExtrudedProtrusion(1, array138, PlaneSide(plane1, 2, 2), 0.005)
7920: stepName = "helpers.CheckFeature"
7921: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7922: stepName = "model.ExtrudedProtrusions.Item"
7923: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "X01b"
7925: stepName = "helpers.BasePlane"
7926: plane1 = BasePlane(doc, "XY")
7927: stepName = "doc.ProfileSets.Add"
7928: ps2 = doc.ProfileSets.Add()
7929: stepName = "ps2.Profiles.Add"
7930: profile3 = ps2.Profiles.Add(plane1)
7931: stepName = "profile3.Lines2d.AddBy2Points"
7932: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
7933: stepName = "profile3.Lines2d.AddBy2Points"
7934: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
7935: stepName = "profile3.Lines2d.AddBy2Points"
7936: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1))
7937: stepName = "profile3.Lines2d.AddBy2Points"
7938: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7939: stepName = "profile3.Relations2d.AddKeypoint"
7940: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7941: stepName = "profile3.Relations2d.AddKeypoint"
7942: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7943: stepName = "profile3.Relations2d.AddKeypoint"
7944: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7945: stepName = "profile3.Relations2d.AddKeypoint"
7946: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7947: stepName = "profile3.Relations2d.AddFix"
7948: profile3.Relations2d.AddFix(line4)
7949: stepName = "profile3.Relations2d.AddFix"
7950: profile3.Relations2d.AddFix(line6)
7951: stepName = "profile3.Dimensions.Constraint"
7952: profile3.Dimensions.Constraint = False
7953: stepName = "profile3.Dimensions.AddLength"
7954: dimension8 = profile3.Dimensions.AddLength(line4)
7955: stepName = "profile3.Dimensions.AddLength"
7956: dimension9 = profile3.Dimensions.AddLength(line5)
7957: stepName = "profile3.Lines2d.AddBy2Points"
7958: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
7959: stepName = "profile3.Lines2d.AddBy2Points"
7960: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
7961: stepName = "profile3.Lines2d.AddBy2Points"
7962: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
7963: stepName = "profile3.Lines2d.AddBy2Points"
7964: line13 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
7965: stepName = "profile3.Relations2d.AddKeypoint"
7966: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
7967: stepName = "profile3.Relations2d.AddKeypoint"
7968: profile3.Relations2d.AddKeypoint(line11, 1, line12, 0)
7969: stepName = "profile3.Relations2d.AddKeypoint"
7970: profile3.Relations2d.AddKeypoint(line12, 1, line13, 0)
7971: stepName = "profile3.Relations2d.AddKeypoint"
7972: profile3.Relations2d.AddKeypoint(line13, 1, line10, 0)
7973: stepName = "profile3.Relations2d.AddFix"
7974: profile3.Relations2d.AddFix(line10)
7975: stepName = "profile3.Relations2d.AddFix"
7976: profile3.Relations2d.AddFix(line12)
7977: stepName = "profile3.Dimensions.Constraint"
7978: profile3.Dimensions.Constraint = False
7979: stepName = "profile3.Dimensions.AddLength"
7980: dimension14 = profile3.Dimensions.AddLength(line10)
7981: stepName = "profile3.Dimensions.AddLength"
7982: dimension15 = profile3.Dimensions.AddLength(line11)
7983: stepName = "profile3.End"
7984: validation16 = profile3.[End](1)
7985: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
7986: stepName = "profile3.Visible"
7987: profile3.Visible = False
7988: stepName = "helpers.BodyVolume"
7989: volume17 = BodyVolume(doc)
7990: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7991: array139 = TypedArray("Profile", New Object() {profile3})
7992: model = doc.Models.AddFiniteExtrudedProtrusion(1, array139, PlaneSide(plane1, 2, 2), 0.005)
7993: stepName = "helpers.CheckFeature"
7994: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7995: stepName = "model.ExtrudedProtrusions.Item"
7996: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "X01c"
7998: stepName = "helpers.BasePlane"
7999: plane1 = BasePlane(doc, "XY")
8000: stepName = "doc.ProfileSets.Add"
8001: ps2 = doc.ProfileSets.Add()
8002: stepName = "ps2.Profiles.Add"
8003: profile3 = ps2.Profiles.Add(plane1)
8004: stepName = "profile3.Lines2d.AddBy2Points"
8005: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
8006: stepName = "profile3.Lines2d.AddBy2Points"
8007: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
8008: stepName = "profile3.Lines2d.AddBy2Points"
8009: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
8010: stepName = "profile3.Lines2d.AddBy2Points"
8011: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
8012: stepName = "profile3.Relations2d.AddKeypoint"
8013: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8014: stepName = "profile3.Relations2d.AddKeypoint"
8015: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8016: stepName = "profile3.Relations2d.AddKeypoint"
8017: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8018: stepName = "profile3.Relations2d.AddKeypoint"
8019: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8020: stepName = "profile3.Relations2d.AddFix"
8021: profile3.Relations2d.AddFix(line4)
8022: stepName = "profile3.Relations2d.AddFix"
8023: profile3.Relations2d.AddFix(line6)
8024: stepName = "profile3.End"
8025: validation8 = profile3.[End](1)
8026: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
8027: stepName = "profile3.Visible"
8028: profile3.Visible = False
8029: stepName = "helpers.BodyVolume"
8030: volume9 = BodyVolume(doc)
8031: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8032: array140 = TypedArray("Profile", New Object() {profile3})
8033: model = doc.Models.AddFiniteExtrudedProtrusion(1, array140, PlaneSide(plane1, 2, 2), 0.005)
8034: stepName = "helpers.CheckFeature"
8035: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8036: stepName = "model.ExtrudedProtrusions.Item"
8037: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X02a"
8039: stepName = "helpers.BasePlane"
8040: plane1 = BasePlane(doc, "XY")
8041: stepName = "doc.ProfileSets.Add"
8042: ps2 = doc.ProfileSets.Add()
8043: stepName = "ps2.Profiles.Add"
8044: profile3 = ps2.Profiles.Add(plane1)
8045: stepName = "profile3.Lines2d.AddBy2Points"
8046: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1))
8047: stepName = "profile3.Lines2d.AddBy2Points"
8048: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1))
8049: stepName = "profile3.Lines2d.AddBy2Points"
8050: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1))
8051: stepName = "profile3.Lines2d.AddBy2Points"
8052: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1))
8053: stepName = "profile3.Relations2d.AddKeypoint"
8054: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8055: stepName = "profile3.Relations2d.AddKeypoint"
8056: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8057: stepName = "profile3.Relations2d.AddKeypoint"
8058: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8059: stepName = "profile3.Relations2d.AddKeypoint"
8060: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8061: stepName = "profile3.Relations2d.AddFix"
8062: profile3.Relations2d.AddFix(line4)
8063: stepName = "profile3.Relations2d.AddFix"
8064: profile3.Relations2d.AddFix(line6)
8065: stepName = "profile3.Dimensions.Constraint"
8066: profile3.Dimensions.Constraint = False
8067: stepName = "profile3.Dimensions.AddLength"
8068: dimension8 = profile3.Dimensions.AddLength(line4)
8069: stepName = "profile3.Dimensions.AddLength"
8070: dimension9 = profile3.Dimensions.AddLength(line5)
8071: stepName = "profile3.Circles2d.AddByCenterRadius"
8072: circle10 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.005)
8073: stepName = "profile3.Relations2d.AddFix"
8074: profile3.Relations2d.AddFix(circle10)
8075: stepName = "profile3.Dimensions.Constraint"
8076: profile3.Dimensions.Constraint = False
8077: stepName = "profile3.Dimensions.AddCircularDiameter"
8078: dimension11 = profile3.Dimensions.AddCircularDiameter(circle10)
8079: stepName = "profile3.End"
8080: validation12 = profile3.[End](8193)
8081: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
8082: stepName = "profile3.Visible"
8083: profile3.Visible = False
8084: stepName = "helpers.BodyVolume"
8085: volume13 = BodyVolume(doc)
8086: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8087: array141 = TypedArray("Profile", New Object() {profile3})
8088: model = doc.Models.AddFiniteExtrudedProtrusion(1, array141, PlaneSide(plane1, 2, 2), 0.005)
8089: stepName = "helpers.CheckFeature"
8090: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8091: stepName = "model.ExtrudedProtrusions.Item"
8092: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X02b"
8094: stepName = "helpers.BasePlane"
8095: plane1 = BasePlane(doc, "XY")
8096: stepName = "doc.ProfileSets.Add"
8097: ps2 = doc.ProfileSets.Add()
8098: stepName = "ps2.Profiles.Add"
8099: profile3 = ps2.Profiles.Add(plane1)
8100: stepName = "profile3.Circles2d.AddByCenterRadius"
8101: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.005)
8102: stepName = "profile3.Relations2d.AddFix"
8103: profile3.Relations2d.AddFix(circle4)
8104: stepName = "profile3.End"
8105: validation5 = profile3.[End](1)
8106: If CInt(validation5) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation5))
8107: stepName = "profile3.Visible"
8108: profile3.Visible = False
8109: stepName = "helpers.BodyVolume"
8110: volume6 = BodyVolume(doc)
8111: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8112: array142 = TypedArray("Profile", New Object() {profile3})
8113: model = doc.Models.AddFiniteExtrudedProtrusion(1, array142, PlaneSide(plane1, 2, 2), 0.005)
8114: stepName = "helpers.CheckFeature"
8115: CheckFeature(doc, model, volume6, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8116: stepName = "model.ExtrudedProtrusions.Item"
8117: feature7 = model.ExtrudedProtrusions.Item(1)
            Case "X02c"
8119: stepName = "helpers.BasePlane"
8120: plane1 = BasePlane(doc, "XY")
8121: stepName = "doc.ProfileSets.Add"
8122: ps2 = doc.ProfileSets.Add()
8123: stepName = "ps2.Profiles.Add"
8124: profile3 = ps2.Profiles.Add(plane1)
8125: stepName = "profile3.Lines2d.AddBy2Points"
8126: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1))
8127: stepName = "profile3.Lines2d.AddBy2Points"
8128: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1))
8129: stepName = "profile3.Lines2d.AddBy2Points"
8130: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1))
8131: stepName = "profile3.Lines2d.AddBy2Points"
8132: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1))
8133: stepName = "profile3.Relations2d.AddKeypoint"
8134: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8135: stepName = "profile3.Relations2d.AddKeypoint"
8136: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8137: stepName = "profile3.Relations2d.AddKeypoint"
8138: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8139: stepName = "profile3.Relations2d.AddKeypoint"
8140: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8141: stepName = "profile3.Relations2d.AddFix"
8142: profile3.Relations2d.AddFix(line4)
8143: stepName = "profile3.Relations2d.AddFix"
8144: profile3.Relations2d.AddFix(line6)
8145: stepName = "profile3.End"
8146: validation8 = profile3.[End](1)
8147: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
8148: stepName = "profile3.Visible"
8149: profile3.Visible = False
8150: stepName = "helpers.BodyVolume"
8151: volume9 = BodyVolume(doc)
8152: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8153: array143 = TypedArray("Profile", New Object() {profile3})
8154: model = doc.Models.AddFiniteExtrudedProtrusion(1, array143, PlaneSide(plane1, 2, 2), 0.005)
8155: stepName = "helpers.CheckFeature"
8156: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8157: stepName = "model.ExtrudedProtrusions.Item"
8158: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X03a"
8160: stepName = "helpers.BasePlane"
8161: plane1 = BasePlane(doc, "XY")
8162: stepName = "doc.ProfileSets.Add"
8163: ps2 = doc.ProfileSets.Add()
8164: stepName = "ps2.Profiles.Add"
8165: profile3 = ps2.Profiles.Add(plane1)
8166: stepName = "profile3.Lines2d.AddBy2Points"
8167: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
8168: stepName = "profile3.Lines2d.AddBy2Points"
8169: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
8170: stepName = "profile3.Lines2d.AddBy2Points"
8171: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
8172: stepName = "profile3.Lines2d.AddBy2Points"
8173: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
8174: stepName = "profile3.Relations2d.AddKeypoint"
8175: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8176: stepName = "profile3.Relations2d.AddKeypoint"
8177: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8178: stepName = "profile3.Relations2d.AddKeypoint"
8179: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8180: stepName = "profile3.Relations2d.AddKeypoint"
8181: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8182: stepName = "profile3.Relations2d.AddFix"
8183: profile3.Relations2d.AddFix(line4)
8184: stepName = "profile3.Relations2d.AddFix"
8185: profile3.Relations2d.AddFix(line6)
8186: stepName = "profile3.End"
8187: validation8 = profile3.[End](1)
8188: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
8189: stepName = "profile3.Visible"
8190: profile3.Visible = False
8191: stepName = "helpers.BodyVolume"
8192: volume9 = BodyVolume(doc)
8193: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8194: array144 = TypedArray("Profile", New Object() {profile3})
8195: model = doc.Models.AddFiniteExtrudedProtrusion(1, array144, PlaneSide(plane1, 2, 2), 0.005)
8196: stepName = "helpers.CheckFeature"
8197: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8198: stepName = "model.ExtrudedProtrusions.Item"
8199: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X03b"
8201: stepName = "helpers.BasePlane"
8202: plane1 = BasePlane(doc, "XY")
8203: stepName = "doc.ProfileSets.Add"
8204: ps2 = doc.ProfileSets.Add()
8205: stepName = "ps2.Profiles.Add"
8206: profile3 = ps2.Profiles.Add(plane1)
8207: stepName = "profile3.Lines2d.AddBy2Points"
8208: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
8209: stepName = "profile3.Lines2d.AddBy2Points"
8210: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
8211: stepName = "profile3.Lines2d.AddBy2Points"
8212: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
8213: stepName = "profile3.Lines2d.AddBy2Points"
8214: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
8215: stepName = "profile3.Relations2d.AddKeypoint"
8216: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8217: stepName = "profile3.Relations2d.AddKeypoint"
8218: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8219: stepName = "profile3.Relations2d.AddKeypoint"
8220: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8221: stepName = "profile3.Relations2d.AddKeypoint"
8222: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8223: stepName = "profile3.Relations2d.AddFix"
8224: profile3.Relations2d.AddFix(line4)
8225: stepName = "profile3.Relations2d.AddFix"
8226: profile3.Relations2d.AddFix(line6)
8227: stepName = "profile3.End"
8228: validation8 = profile3.[End](1)
8229: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
8230: stepName = "profile3.Visible"
8231: profile3.Visible = False
8232: stepName = "helpers.BodyVolume"
8233: volume9 = BodyVolume(doc)
8234: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8235: array145 = TypedArray("Profile", New Object() {profile3})
8236: model = doc.Models.AddFiniteExtrudedProtrusion(1, array145, PlaneSide(plane1, 2, 2), 0.005)
8237: stepName = "helpers.CheckFeature"
8238: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8239: stepName = "model.ExtrudedProtrusions.Item"
8240: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X03c"
8242: stepName = "helpers.BasePlane"
8243: plane1 = BasePlane(doc, "XY")
8244: stepName = "doc.ProfileSets.Add"
8245: ps2 = doc.ProfileSets.Add()
8246: stepName = "ps2.Profiles.Add"
8247: profile3 = ps2.Profiles.Add(plane1)
8248: stepName = "profile3.Lines2d.AddBy2Points"
8249: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
8250: stepName = "profile3.Lines2d.AddBy2Points"
8251: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
8252: stepName = "profile3.Lines2d.AddBy2Points"
8253: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
8254: stepName = "profile3.Lines2d.AddBy2Points"
8255: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
8256: stepName = "profile3.Lines2d.AddBy2Points"
8257: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
8258: stepName = "profile3.Lines2d.AddBy2Points"
8259: line9 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.05, 0.03, 0.0, 0), Coordinate(profile3, 0.05, 0.03, 0.0, 1))
8260: stepName = "profile3.Lines2d.AddBy2Points"
8261: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.03, 0.0, 0), Coordinate(profile3, 0.05, 0.03, 0.0, 1), Coordinate(profile3, 0.02, 0.03, 0.0, 0), Coordinate(profile3, 0.02, 0.03, 0.0, 1))
8262: stepName = "profile3.Lines2d.AddBy2Points"
8263: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.03, 0.0, 0), Coordinate(profile3, 0.02, 0.03, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
8264: stepName = "profile3.Relations2d.AddKeypoint"
8265: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8266: stepName = "profile3.Relations2d.AddKeypoint"
8267: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8268: stepName = "profile3.Relations2d.AddKeypoint"
8269: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8270: stepName = "profile3.Relations2d.AddKeypoint"
8271: profile3.Relations2d.AddKeypoint(line7, 1, line8, 0)
8272: stepName = "profile3.Relations2d.AddKeypoint"
8273: profile3.Relations2d.AddKeypoint(line8, 1, line9, 0)
8274: stepName = "profile3.Relations2d.AddKeypoint"
8275: profile3.Relations2d.AddKeypoint(line9, 1, line10, 0)
8276: stepName = "profile3.Relations2d.AddKeypoint"
8277: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
8278: stepName = "profile3.Relations2d.AddKeypoint"
8279: profile3.Relations2d.AddKeypoint(line11, 1, line4, 0)
8280: stepName = "profile3.Relations2d.AddFix"
8281: profile3.Relations2d.AddFix(line4)
8282: stepName = "profile3.Relations2d.AddFix"
8283: profile3.Relations2d.AddFix(line6)
8284: stepName = "profile3.Relations2d.AddFix"
8285: profile3.Relations2d.AddFix(line8)
8286: stepName = "profile3.Relations2d.AddFix"
8287: profile3.Relations2d.AddFix(line10)
8288: stepName = "profile3.End"
8289: validation12 = profile3.[End](1)
8290: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
8291: stepName = "profile3.Visible"
8292: profile3.Visible = False
8293: stepName = "helpers.BodyVolume"
8294: volume13 = BodyVolume(doc)
8295: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8296: array146 = TypedArray("Profile", New Object() {profile3})
8297: model = doc.Models.AddFiniteExtrudedProtrusion(1, array146, PlaneSide(plane1, 2, 2), 0.005)
8298: stepName = "helpers.CheckFeature"
8299: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8300: stepName = "model.ExtrudedProtrusions.Item"
8301: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X04a"
8303: stepName = "helpers.BasePlane"
8304: plane1 = BasePlane(doc, "XY")
8305: stepName = "doc.ProfileSets.Add"
8306: ps2 = doc.ProfileSets.Add()
8307: stepName = "ps2.Profiles.Add"
8308: profile3 = ps2.Profiles.Add(plane1)
8309: stepName = "profile3.Lines2d.AddBy2Points"
8310: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
8311: stepName = "profile3.Lines2d.AddBy2Points"
8312: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
8313: stepName = "profile3.Lines2d.AddBy2Points"
8314: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
8315: stepName = "profile3.Lines2d.AddBy2Points"
8316: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
8317: stepName = "profile3.Relations2d.AddKeypoint"
8318: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8319: stepName = "profile3.Relations2d.AddKeypoint"
8320: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8321: stepName = "profile3.Relations2d.AddKeypoint"
8322: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8323: stepName = "profile3.Relations2d.AddKeypoint"
8324: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8325: stepName = "profile3.Relations2d.AddFix"
8326: profile3.Relations2d.AddFix(line4)
8327: stepName = "profile3.Relations2d.AddFix"
8328: profile3.Relations2d.AddFix(line6)
8329: stepName = "profile3.Dimensions.Constraint"
8330: profile3.Dimensions.Constraint = False
8331: stepName = "profile3.Dimensions.AddLength"
8332: dimension8 = profile3.Dimensions.AddLength(line4)
8333: stepName = "profile3.Dimensions.AddLength"
8334: dimension9 = profile3.Dimensions.AddLength(line5)
8335: stepName = "profile3.End"
8336: validation10 = profile3.[End](12)
8337: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
8338: stepName = "profile3.Visible"
8339: profile3.Visible = False
8340: stepName = "helpers.BodyVolume"
8341: volume11 = BodyVolume(doc)
8342: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8343: array147 = TypedArray("Profile", New Object() {profile3})
8344: model = doc.Models.AddFiniteExtrudedProtrusion(1, array147, PlaneSide(plane1, 2, 2), 0.01)
8345: stepName = "helpers.CheckFeature"
8346: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8347: stepName = "model.ExtrudedProtrusions.Item"
8348: feature12 = model.ExtrudedProtrusions.Item(1)
8349: stepName = "helpers.FaceAt"
8350: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
8351: stepName = "doc.RefPlanes.AddParallelByDistance"
8352: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
8353: stepName = "doc.ProfileSets.Add"
8354: ps15 = doc.ProfileSets.Add()
8355: stepName = "ps15.Profiles.Add"
8356: profile16 = ps15.Profiles.Add(plane14)
8357: stepName = "profile16.Lines2d.AddBy2Points"
8358: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.015, 0.01, 0), Coordinate(profile16, -0.005, 0.015, 0.01, 1), Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1))
8359: stepName = "profile16.Dimensions.Constraint"
8360: profile16.Dimensions.Constraint = False
8361: stepName = "profile16.Dimensions.AddLength"
8362: dimension18 = profile16.Dimensions.AddLength(line17)
8363: stepName = "profile16.Lines2d.AddBy2Points"
8364: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1))
8365: stepName = "profile16.Dimensions.Constraint"
8366: profile16.Dimensions.Constraint = False
8367: stepName = "profile16.Dimensions.AddLength"
8368: dimension20 = profile16.Dimensions.AddLength(line19)
8369: stepName = "profile16.Lines2d.AddBy2Points"
8370: line21 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.015, 0.01, 0), Coordinate(profile16, 0.005, 0.015, 0.01, 1))
8371: stepName = "profile16.Dimensions.Constraint"
8372: profile16.Dimensions.Constraint = False
8373: stepName = "profile16.Dimensions.AddLength"
8374: dimension22 = profile16.Dimensions.AddLength(line21)
8375: stepName = "profile16.Relations2d.AddKeypoint"
8376: profile16.Relations2d.AddKeypoint(line17, 1, line19, 0)
8377: stepName = "profile16.Relations2d.AddKeypoint"
8378: profile16.Relations2d.AddKeypoint(line19, 1, line21, 0)
8379: stepName = "profile16.Relations2d.AddFix"
8380: profile16.Relations2d.AddFix(line17)
8381: stepName = "helpers.EdgeAt"
8382: edge23 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
8383: stepName = "profile16.ProjectEdge"
8384: profile16.ProjectEdge(edge23)
8385: stepName = "profile16.End"
8386: validation24 = profile16.[End](1)
8387: stepName = "profile16.Visible"
8388: profile16.Visible = False
8389: stepName = "helpers.BodyVolume"
8390: volume26 = BodyVolume(doc)
8391: stepName = "model.ExtrudedProtrusions.AddFinite"
8392: feature25 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 2, 2), 0.005)
8393: stepName = "helpers.CheckFeature"
8394: CheckFeature(doc, feature25, volume26, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "X04b"
8396: stepName = "helpers.BasePlane"
8397: plane1 = BasePlane(doc, "XY")
8398: stepName = "doc.ProfileSets.Add"
8399: ps2 = doc.ProfileSets.Add()
8400: stepName = "ps2.Profiles.Add"
8401: profile3 = ps2.Profiles.Add(plane1)
8402: stepName = "profile3.Lines2d.AddBy2Points"
8403: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
8404: stepName = "profile3.Lines2d.AddBy2Points"
8405: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
8406: stepName = "profile3.Lines2d.AddBy2Points"
8407: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
8408: stepName = "profile3.Lines2d.AddBy2Points"
8409: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
8410: stepName = "profile3.Relations2d.AddKeypoint"
8411: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8412: stepName = "profile3.Relations2d.AddKeypoint"
8413: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8414: stepName = "profile3.Relations2d.AddKeypoint"
8415: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8416: stepName = "profile3.Relations2d.AddKeypoint"
8417: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8418: stepName = "profile3.Relations2d.AddFix"
8419: profile3.Relations2d.AddFix(line4)
8420: stepName = "profile3.Relations2d.AddFix"
8421: profile3.Relations2d.AddFix(line6)
8422: stepName = "profile3.Dimensions.Constraint"
8423: profile3.Dimensions.Constraint = False
8424: stepName = "profile3.Dimensions.AddLength"
8425: dimension8 = profile3.Dimensions.AddLength(line4)
8426: stepName = "profile3.Dimensions.AddLength"
8427: dimension9 = profile3.Dimensions.AddLength(line5)
8428: stepName = "profile3.End"
8429: validation10 = profile3.[End](12)
8430: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
8431: stepName = "profile3.Visible"
8432: profile3.Visible = False
8433: stepName = "helpers.BodyVolume"
8434: volume11 = BodyVolume(doc)
8435: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8436: array148 = TypedArray("Profile", New Object() {profile3})
8437: model = doc.Models.AddFiniteExtrudedProtrusion(1, array148, PlaneSide(plane1, 2, 2), 0.01)
8438: stepName = "helpers.CheckFeature"
8439: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8440: stepName = "model.ExtrudedProtrusions.Item"
8441: feature12 = model.ExtrudedProtrusions.Item(1)
8442: stepName = "helpers.FaceAt"
8443: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
8444: stepName = "doc.RefPlanes.AddParallelByDistance"
8445: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
8446: stepName = "doc.ProfileSets.Add"
8447: ps15 = doc.ProfileSets.Add()
8448: stepName = "ps15.Profiles.Add"
8449: profile16 = ps15.Profiles.Add(plane14)
8450: stepName = "profile16.Lines2d.AddBy2Points"
8451: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.015, 0.01, 0), Coordinate(profile16, -0.005, 0.015, 0.01, 1), Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1))
8452: stepName = "profile16.Dimensions.Constraint"
8453: profile16.Dimensions.Constraint = False
8454: stepName = "profile16.Dimensions.AddLength"
8455: dimension18 = profile16.Dimensions.AddLength(line17)
8456: stepName = "profile16.Lines2d.AddBy2Points"
8457: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1))
8458: stepName = "profile16.Dimensions.Constraint"
8459: profile16.Dimensions.Constraint = False
8460: stepName = "profile16.Dimensions.AddLength"
8461: dimension20 = profile16.Dimensions.AddLength(line19)
8462: stepName = "profile16.Lines2d.AddBy2Points"
8463: line21 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.015, 0.01, 0), Coordinate(profile16, 0.005, 0.015, 0.01, 1))
8464: stepName = "profile16.Dimensions.Constraint"
8465: profile16.Dimensions.Constraint = False
8466: stepName = "profile16.Dimensions.AddLength"
8467: dimension22 = profile16.Dimensions.AddLength(line21)
8468: stepName = "profile16.Relations2d.AddKeypoint"
8469: profile16.Relations2d.AddKeypoint(line17, 1, line19, 0)
8470: stepName = "profile16.Relations2d.AddKeypoint"
8471: profile16.Relations2d.AddKeypoint(line19, 1, line21, 0)
8472: stepName = "profile16.Relations2d.AddFix"
8473: profile16.Relations2d.AddFix(line17)
8474: stepName = "helpers.EdgeAt"
8475: edge23 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
8476: stepName = "profile16.ProjectEdge"
8477: profile16.ProjectEdge(edge23)
8478: stepName = "profile16.End"
8479: validation24 = profile16.[End](1)
8480: stepName = "profile16.Visible"
8481: profile16.Visible = False
8482: stepName = "helpers.BodyVolume"
8483: volume26 = BodyVolume(doc)
8484: stepName = "model.ExtrudedCutouts.AddFinite"
8485: feature25 = model.ExtrudedCutouts.AddFinite(profile16, 1, PlaneSide(plane14, 2, 1), 0.003)
8486: stepName = "helpers.CheckFeature"
8487: CheckFeature(doc, feature25, volume26, "change", "model.ExtrudedCutouts.AddFinite", False)
            Case "X05a"
8489: stepName = "helpers.BasePlane"
8490: plane1 = BasePlane(doc, "XY")
8491: stepName = "doc.ProfileSets.Add"
8492: ps2 = doc.ProfileSets.Add()
8493: stepName = "ps2.Profiles.Add"
8494: profile3 = ps2.Profiles.Add(plane1)
8495: stepName = "profile3.Lines2d.AddBy2Points"
8496: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
8497: stepName = "profile3.Lines2d.AddBy2Points"
8498: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
8499: stepName = "profile3.Lines2d.AddBy2Points"
8500: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
8501: stepName = "profile3.Lines2d.AddBy2Points"
8502: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
8503: stepName = "profile3.Relations2d.AddKeypoint"
8504: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8505: stepName = "profile3.Relations2d.AddKeypoint"
8506: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8507: stepName = "profile3.Relations2d.AddKeypoint"
8508: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8509: stepName = "profile3.Relations2d.AddKeypoint"
8510: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8511: stepName = "profile3.Relations2d.AddFix"
8512: profile3.Relations2d.AddFix(line4)
8513: stepName = "profile3.Relations2d.AddFix"
8514: profile3.Relations2d.AddFix(line6)
8515: stepName = "profile3.End"
8516: validation8 = profile3.[End](1)
8517: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
8518: stepName = "profile3.Visible"
8519: profile3.Visible = False
8520: stepName = "helpers.BodyVolume"
8521: volume9 = BodyVolume(doc)
8522: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8523: array149 = TypedArray("Profile", New Object() {profile3})
8524: model = doc.Models.AddFiniteExtrudedProtrusion(1, array149, PlaneSide(plane1, 2, 2), 0.005)
8525: stepName = "helpers.CheckFeature"
8526: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8527: stepName = "model.ExtrudedProtrusions.Item"
8528: feature10 = model.ExtrudedProtrusions.Item(1)
8529: stepName = "helpers.BasePlane"
8530: plane11 = BasePlane(doc, "XY")
8531: stepName = "doc.ProfileSets.Add"
8532: ps12 = doc.ProfileSets.Add()
8533: stepName = "ps12.Profiles.Add"
8534: profile13 = ps12.Profiles.Add(plane11)
8535: stepName = "profile13.Lines2d.AddBy2Points"
8536: line14 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1))
8537: stepName = "profile13.Lines2d.AddBy2Points"
8538: line15 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1))
8539: stepName = "profile13.Lines2d.AddBy2Points"
8540: line16 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1))
8541: stepName = "profile13.Lines2d.AddBy2Points"
8542: line17 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1))
8543: stepName = "profile13.Relations2d.AddKeypoint"
8544: profile13.Relations2d.AddKeypoint(line14, 1, line15, 0)
8545: stepName = "profile13.Relations2d.AddKeypoint"
8546: profile13.Relations2d.AddKeypoint(line15, 1, line16, 0)
8547: stepName = "profile13.Relations2d.AddKeypoint"
8548: profile13.Relations2d.AddKeypoint(line16, 1, line17, 0)
8549: stepName = "profile13.Relations2d.AddKeypoint"
8550: profile13.Relations2d.AddKeypoint(line17, 1, line14, 0)
8551: stepName = "profile13.Relations2d.AddFix"
8552: profile13.Relations2d.AddFix(line14)
8553: stepName = "profile13.Relations2d.AddFix"
8554: profile13.Relations2d.AddFix(line16)
8555: stepName = "profile13.End"
8556: validation18 = profile13.[End](1)
8557: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
8558: stepName = "profile13.Visible"
8559: profile13.Visible = False
8560: stepName = "helpers.BodyVolume"
8561: volume20 = BodyVolume(doc)
8562: stepName = "model.ExtrudedProtrusions.AddFinite"
8563: feature19 = model.ExtrudedProtrusions.AddFinite(profile13, 1, PlaneSide(plane11, 2, 2), 0.01)
8564: stepName = "helpers.CheckFeature"
8565: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "X05b"
8567: stepName = "helpers.BasePlane"
8568: plane1 = BasePlane(doc, "XY")
8569: stepName = "doc.ProfileSets.Add"
8570: ps2 = doc.ProfileSets.Add()
8571: stepName = "ps2.Profiles.Add"
8572: profile3 = ps2.Profiles.Add(plane1)
8573: stepName = "profile3.Lines2d.AddBy2Points"
8574: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
8575: stepName = "profile3.Lines2d.AddBy2Points"
8576: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
8577: stepName = "profile3.Lines2d.AddBy2Points"
8578: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
8579: stepName = "profile3.Lines2d.AddBy2Points"
8580: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
8581: stepName = "profile3.Relations2d.AddKeypoint"
8582: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8583: stepName = "profile3.Relations2d.AddKeypoint"
8584: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8585: stepName = "profile3.Relations2d.AddKeypoint"
8586: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8587: stepName = "profile3.Relations2d.AddKeypoint"
8588: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8589: stepName = "profile3.Relations2d.AddFix"
8590: profile3.Relations2d.AddFix(line4)
8591: stepName = "profile3.Relations2d.AddFix"
8592: profile3.Relations2d.AddFix(line6)
8593: stepName = "profile3.End"
8594: validation8 = profile3.[End](1)
8595: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
8596: stepName = "profile3.Visible"
8597: profile3.Visible = False
8598: stepName = "helpers.BodyVolume"
8599: volume9 = BodyVolume(doc)
8600: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8601: array150 = TypedArray("Profile", New Object() {profile3})
8602: model = doc.Models.AddFiniteExtrudedProtrusion(1, array150, PlaneSide(plane1, 2, 2), 0.005)
8603: stepName = "helpers.CheckFeature"
8604: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8605: stepName = "model.ExtrudedProtrusions.Item"
8606: feature10 = model.ExtrudedProtrusions.Item(1)
8607: stepName = "helpers.BasePlane"
8608: plane11 = BasePlane(doc, "XY")
8609: stepName = "doc.ProfileSets.Add"
8610: ps12 = doc.ProfileSets.Add()
8611: stepName = "ps12.Profiles.Add"
8612: profile13 = ps12.Profiles.Add(plane11)
8613: stepName = "profile13.Lines2d.AddBy2Points"
8614: line14 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1))
8615: stepName = "profile13.Lines2d.AddBy2Points"
8616: line15 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1))
8617: stepName = "profile13.Lines2d.AddBy2Points"
8618: line16 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1))
8619: stepName = "profile13.Lines2d.AddBy2Points"
8620: line17 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1))
8621: stepName = "profile13.Relations2d.AddKeypoint"
8622: profile13.Relations2d.AddKeypoint(line14, 1, line15, 0)
8623: stepName = "profile13.Relations2d.AddKeypoint"
8624: profile13.Relations2d.AddKeypoint(line15, 1, line16, 0)
8625: stepName = "profile13.Relations2d.AddKeypoint"
8626: profile13.Relations2d.AddKeypoint(line16, 1, line17, 0)
8627: stepName = "profile13.Relations2d.AddKeypoint"
8628: profile13.Relations2d.AddKeypoint(line17, 1, line14, 0)
8629: stepName = "profile13.Relations2d.AddFix"
8630: profile13.Relations2d.AddFix(line14)
8631: stepName = "profile13.Relations2d.AddFix"
8632: profile13.Relations2d.AddFix(line16)
8633: stepName = "profile13.End"
8634: validation18 = profile13.[End](1)
8635: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
8636: stepName = "profile13.Visible"
8637: profile13.Visible = False
8638: stepName = "helpers.BodyVolume"
8639: volume20 = BodyVolume(doc)
8640: stepName = "model.ExtrudedProtrusions.AddFinite"
8641: feature19 = model.ExtrudedProtrusions.AddFinite(profile13, 1, PlaneSide(plane11, 2, 2), 0.015)
8642: stepName = "helpers.CheckFeature"
8643: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "X06a"
8645: stepName = "helpers.BasePlane"
8646: plane1 = BasePlane(doc, "XY")
8647: stepName = "doc.ProfileSets.Add"
8648: ps2 = doc.ProfileSets.Add()
8649: stepName = "ps2.Profiles.Add"
8650: profile3 = ps2.Profiles.Add(plane1)
8651: stepName = "profile3.Lines2d.AddBy2Points"
8652: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
8653: stepName = "profile3.Dimensions.Constraint"
8654: profile3.Dimensions.Constraint = False
8655: stepName = "profile3.Dimensions.AddLength"
8656: dimension5 = profile3.Dimensions.AddLength(line4)
8657: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
8658: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
8659: stepName = "profile3.Dimensions.Constraint"
8660: profile3.Dimensions.Constraint = False
8661: stepName = "profile3.Dimensions.AddCircularDiameter"
8662: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
8663: stepName = "profile3.Relations2d.AddKeypoint"
8664: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
8665: stepName = "profile3.Relations2d.AddFix"
8666: profile3.Relations2d.AddFix(line4)
8667: stepName = "profile3.End"
8668: validation8 = profile3.[End](12)
8669: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
8670: stepName = "profile3.Visible"
8671: profile3.Visible = False
8672: stepName = "helpers.BodyVolume"
8673: volume9 = BodyVolume(doc)
8674: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8675: array151 = TypedArray("Profile", New Object() {profile3})
8676: model = doc.Models.AddFiniteExtrudedProtrusion(1, array151, PlaneSide(plane1, 2, 2), 0.005)
8677: stepName = "helpers.CheckFeature"
8678: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8679: stepName = "model.ExtrudedProtrusions.Item"
8680: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X06b"
8682: stepName = "helpers.BasePlane"
8683: plane1 = BasePlane(doc, "XY")
8684: stepName = "doc.ProfileSets.Add"
8685: ps2 = doc.ProfileSets.Add()
8686: stepName = "ps2.Profiles.Add"
8687: profile3 = ps2.Profiles.Add(plane1)
8688: stepName = "profile3.Lines2d.AddBy2Points"
8689: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
8690: stepName = "profile3.Dimensions.Constraint"
8691: profile3.Dimensions.Constraint = False
8692: stepName = "profile3.Dimensions.AddLength"
8693: dimension5 = profile3.Dimensions.AddLength(line4)
8694: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
8695: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, -0.0, -0.0, 0.0, 0), Coordinate(profile3, -0.0, -0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
8696: stepName = "profile3.Dimensions.Constraint"
8697: profile3.Dimensions.Constraint = False
8698: stepName = "profile3.Dimensions.AddCircularDiameter"
8699: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
8700: stepName = "profile3.Relations2d.AddKeypoint"
8701: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
8702: stepName = "profile3.Relations2d.AddFix"
8703: profile3.Relations2d.AddFix(line4)
8704: stepName = "profile3.End"
8705: validation8 = profile3.[End](12)
8706: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
8707: stepName = "profile3.Visible"
8708: profile3.Visible = False
8709: stepName = "helpers.BodyVolume"
8710: volume9 = BodyVolume(doc)
8711: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8712: array152 = TypedArray("Profile", New Object() {profile3})
8713: model = doc.Models.AddFiniteExtrudedProtrusion(1, array152, PlaneSide(plane1, 2, 2), 0.005)
8714: stepName = "helpers.CheckFeature"
8715: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8716: stepName = "model.ExtrudedProtrusions.Item"
8717: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X06c"
8719: stepName = "helpers.BasePlane"
8720: plane1 = BasePlane(doc, "XY")
8721: stepName = "doc.ProfileSets.Add"
8722: ps2 = doc.ProfileSets.Add()
8723: stepName = "ps2.Profiles.Add"
8724: profile3 = ps2.Profiles.Add(plane1)
8725: stepName = "profile3.Lines2d.AddBy2Points"
8726: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.005, 0.0, 0), Coordinate(profile3, -0.01, -0.005, 0.0, 1), Coordinate(profile3, 0.01, -0.005, 0.0, 0), Coordinate(profile3, 0.01, -0.005, 0.0, 1))
8727: stepName = "profile3.Dimensions.Constraint"
8728: profile3.Dimensions.Constraint = False
8729: stepName = "profile3.Dimensions.AddLength"
8730: dimension5 = profile3.Dimensions.AddLength(line4)
8731: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
8732: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, -0.005, 0.0, 0), Coordinate(profile3, 0.01, -0.005, 0.0, 1), Coordinate(profile3, 0.01, 0.005, 0.0, 0), Coordinate(profile3, 0.01, 0.005, 0.0, 1))
8733: stepName = "profile3.Dimensions.Constraint"
8734: profile3.Dimensions.Constraint = False
8735: stepName = "profile3.Dimensions.AddCircularDiameter"
8736: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
8737: stepName = "profile3.Lines2d.AddBy2Points"
8738: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.005, 0.0, 0), Coordinate(profile3, 0.01, 0.005, 0.0, 1), Coordinate(profile3, -0.01, 0.005, 0.0, 0), Coordinate(profile3, -0.01, 0.005, 0.0, 1))
8739: stepName = "profile3.Dimensions.Constraint"
8740: profile3.Dimensions.Constraint = False
8741: stepName = "profile3.Dimensions.AddLength"
8742: dimension9 = profile3.Dimensions.AddLength(line8)
8743: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
8744: arc10 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.005, 0.0, 0), Coordinate(profile3, -0.01, 0.005, 0.0, 1), Coordinate(profile3, -0.01, -0.005, 0.0, 0), Coordinate(profile3, -0.01, -0.005, 0.0, 1))
8745: stepName = "profile3.Dimensions.Constraint"
8746: profile3.Dimensions.Constraint = False
8747: stepName = "profile3.Dimensions.AddCircularDiameter"
8748: dimension11 = profile3.Dimensions.AddCircularDiameter(arc10)
8749: stepName = "profile3.Relations2d.AddKeypoint"
8750: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
8751: stepName = "profile3.Relations2d.AddKeypoint"
8752: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
8753: stepName = "profile3.Relations2d.AddKeypoint"
8754: profile3.Relations2d.AddKeypoint(line8, 1, arc10, 1)
8755: stepName = "profile3.Relations2d.AddFix"
8756: profile3.Relations2d.AddFix(line4)
8757: stepName = "profile3.End"
8758: validation12 = profile3.[End](12)
8759: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
8760: stepName = "profile3.Visible"
8761: profile3.Visible = False
8762: stepName = "helpers.BodyVolume"
8763: volume13 = BodyVolume(doc)
8764: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8765: array153 = TypedArray("Profile", New Object() {profile3})
8766: model = doc.Models.AddFiniteExtrudedProtrusion(1, array153, PlaneSide(plane1, 2, 2), 0.005)
8767: stepName = "helpers.CheckFeature"
8768: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8769: stepName = "model.ExtrudedProtrusions.Item"
8770: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X07a"
8772: stepName = "helpers.BasePlane"
8773: plane1 = BasePlane(doc, "XY")
8774: stepName = "doc.ProfileSets.Add"
8775: ps2 = doc.ProfileSets.Add()
8776: stepName = "ps2.Profiles.Add"
8777: profile3 = ps2.Profiles.Add(plane1)
8778: stepName = "profile3.Lines2d.AddBy2Points"
8779: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
8780: stepName = "profile3.Lines2d.AddBy2Points"
8781: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
8782: stepName = "profile3.Lines2d.AddBy2Points"
8783: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
8784: stepName = "profile3.Lines2d.AddBy2Points"
8785: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
8786: stepName = "profile3.Relations2d.AddKeypoint"
8787: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8788: stepName = "profile3.Relations2d.AddKeypoint"
8789: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8790: stepName = "profile3.Relations2d.AddKeypoint"
8791: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8792: stepName = "profile3.Relations2d.AddKeypoint"
8793: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8794: stepName = "profile3.Relations2d.AddFix"
8795: profile3.Relations2d.AddFix(line4)
8796: stepName = "profile3.Relations2d.AddFix"
8797: profile3.Relations2d.AddFix(line6)
8798: stepName = "profile3.Dimensions.Constraint"
8799: profile3.Dimensions.Constraint = False
8800: stepName = "profile3.Dimensions.AddLength"
8801: dimension8 = profile3.Dimensions.AddLength(line4)
8802: stepName = "profile3.Dimensions.AddLength"
8803: dimension9 = profile3.Dimensions.AddLength(line5)
8804: stepName = "profile3.Lines2d.AddBy2Points"
8805: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
8806: stepName = "profile3.ToggleConstruction"
8807: profile3.ToggleConstruction(line10)
8808: stepName = "profile3.Relations2d.AddFix"
8809: profile3.Relations2d.AddFix(line10)
8810: stepName = "profile3.Lines2d.AddBy2Points"
8811: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
8812: stepName = "profile3.ToggleConstruction"
8813: profile3.ToggleConstruction(line11)
8814: stepName = "profile3.Relations2d.AddFix"
8815: profile3.Relations2d.AddFix(line11)
8816: stepName = "profile3.End"
8817: validation12 = profile3.[End](1)
8818: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
8819: stepName = "profile3.Visible"
8820: profile3.Visible = False
8821: stepName = "helpers.BodyVolume"
8822: volume13 = BodyVolume(doc)
8823: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8824: array154 = TypedArray("Profile", New Object() {profile3})
8825: model = doc.Models.AddFiniteExtrudedProtrusion(1, array154, PlaneSide(plane1, 2, 2), 0.01)
8826: stepName = "helpers.CheckFeature"
8827: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8828: stepName = "model.ExtrudedProtrusions.Item"
8829: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X07b"
8831: stepName = "helpers.BasePlane"
8832: plane1 = BasePlane(doc, "XY")
8833: stepName = "doc.ProfileSets.Add"
8834: ps2 = doc.ProfileSets.Add()
8835: stepName = "ps2.Profiles.Add"
8836: profile3 = ps2.Profiles.Add(plane1)
8837: stepName = "profile3.Lines2d.AddBy2Points"
8838: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
8839: stepName = "profile3.Lines2d.AddBy2Points"
8840: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
8841: stepName = "profile3.Lines2d.AddBy2Points"
8842: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
8843: stepName = "profile3.Lines2d.AddBy2Points"
8844: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
8845: stepName = "profile3.Relations2d.AddKeypoint"
8846: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8847: stepName = "profile3.Relations2d.AddKeypoint"
8848: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8849: stepName = "profile3.Relations2d.AddKeypoint"
8850: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8851: stepName = "profile3.Relations2d.AddKeypoint"
8852: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8853: stepName = "profile3.Relations2d.AddFix"
8854: profile3.Relations2d.AddFix(line4)
8855: stepName = "profile3.Relations2d.AddFix"
8856: profile3.Relations2d.AddFix(line6)
8857: stepName = "profile3.End"
8858: validation8 = profile3.[End](1)
8859: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
8860: stepName = "profile3.Visible"
8861: profile3.Visible = False
8862: stepName = "helpers.BodyVolume"
8863: volume9 = BodyVolume(doc)
8864: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8865: array155 = TypedArray("Profile", New Object() {profile3})
8866: model = doc.Models.AddFiniteExtrudedProtrusion(1, array155, PlaneSide(plane1, 2, 2), 0.01)
8867: stepName = "helpers.CheckFeature"
8868: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8869: stepName = "model.ExtrudedProtrusions.Item"
8870: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X08a"
8872: stepName = "helpers.BasePlane"
8873: plane1 = BasePlane(doc, "XY")
8874: stepName = "doc.ProfileSets.Add"
8875: ps2 = doc.ProfileSets.Add()
8876: stepName = "ps2.Profiles.Add"
8877: profile3 = ps2.Profiles.Add(plane1)
8878: stepName = "profile3.Lines2d.AddBy2Points"
8879: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
8880: stepName = "profile3.Dimensions.Constraint"
8881: profile3.Dimensions.Constraint = False
8882: stepName = "profile3.Dimensions.AddLength"
8883: dimension5 = profile3.Dimensions.AddLength(line4)
8884: stepName = "profile3.Lines2d.AddBy2Points"
8885: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.012, 0.0, 0), Coordinate(profile3, 0.01, 0.012, 0.0, 1))
8886: stepName = "profile3.Dimensions.Constraint"
8887: profile3.Dimensions.Constraint = False
8888: stepName = "profile3.Dimensions.AddLength"
8889: dimension7 = profile3.Dimensions.AddLength(line6)
8890: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
8891: arc8 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.007, 0.012, 0.0, 0), Coordinate(profile3, 0.007, 0.012, 0.0, 1), Coordinate(profile3, 0.01, 0.012, 0.0, 0), Coordinate(profile3, 0.01, 0.012, 0.0, 1), Coordinate(profile3, 0.007, 0.015, 0.0, 0), Coordinate(profile3, 0.007, 0.015, 0.0, 1))
8892: stepName = "profile3.Dimensions.Constraint"
8893: profile3.Dimensions.Constraint = False
8894: stepName = "profile3.Dimensions.AddCircularDiameter"
8895: dimension9 = profile3.Dimensions.AddCircularDiameter(arc8)
8896: stepName = "profile3.Lines2d.AddBy2Points"
8897: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.007, 0.015, 0.0, 0), Coordinate(profile3, 0.007, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
8898: stepName = "profile3.Dimensions.Constraint"
8899: profile3.Dimensions.Constraint = False
8900: stepName = "profile3.Dimensions.AddLength"
8901: dimension11 = profile3.Dimensions.AddLength(line10)
8902: stepName = "profile3.Lines2d.AddBy2Points"
8903: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
8904: stepName = "profile3.Dimensions.Constraint"
8905: profile3.Dimensions.Constraint = False
8906: stepName = "profile3.Dimensions.AddLength"
8907: dimension13 = profile3.Dimensions.AddLength(line12)
8908: stepName = "profile3.Relations2d.AddKeypoint"
8909: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
8910: stepName = "profile3.Relations2d.AddKeypoint"
8911: profile3.Relations2d.AddKeypoint(line6, 1, arc8, 1)
8912: stepName = "profile3.Relations2d.AddKeypoint"
8913: profile3.Relations2d.AddKeypoint(arc8, 2, line10, 0)
8914: stepName = "profile3.Relations2d.AddKeypoint"
8915: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
8916: stepName = "profile3.Relations2d.AddFix"
8917: profile3.Relations2d.AddFix(line4)
8918: stepName = "profile3.End"
8919: validation14 = profile3.[End](12)
8920: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
8921: stepName = "profile3.Visible"
8922: profile3.Visible = False
8923: stepName = "helpers.BodyVolume"
8924: volume15 = BodyVolume(doc)
8925: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8926: array156 = TypedArray("Profile", New Object() {profile3})
8927: model = doc.Models.AddFiniteExtrudedProtrusion(1, array156, PlaneSide(plane1, 2, 2), 0.01)
8928: stepName = "helpers.CheckFeature"
8929: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8930: stepName = "model.ExtrudedProtrusions.Item"
8931: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "X08b"
8933: stepName = "helpers.BasePlane"
8934: plane1 = BasePlane(doc, "XY")
8935: stepName = "doc.ProfileSets.Add"
8936: ps2 = doc.ProfileSets.Add()
8937: stepName = "ps2.Profiles.Add"
8938: profile3 = ps2.Profiles.Add(plane1)
8939: stepName = "profile3.Lines2d.AddBy2Points"
8940: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
8941: stepName = "profile3.Dimensions.Constraint"
8942: profile3.Dimensions.Constraint = False
8943: stepName = "profile3.Dimensions.AddLength"
8944: dimension5 = profile3.Dimensions.AddLength(line4)
8945: stepName = "profile3.Lines2d.AddBy2Points"
8946: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
8947: stepName = "profile3.Dimensions.Constraint"
8948: profile3.Dimensions.Constraint = False
8949: stepName = "profile3.Dimensions.AddLength"
8950: dimension7 = profile3.Dimensions.AddLength(line6)
8951: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
8952: arc8 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.005, 0.01, 0.0, 0), Coordinate(profile3, 0.005, 0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, 0.005, 0.015, 0.0, 0), Coordinate(profile3, 0.005, 0.015, 0.0, 1))
8953: stepName = "profile3.Dimensions.Constraint"
8954: profile3.Dimensions.Constraint = False
8955: stepName = "profile3.Dimensions.AddCircularDiameter"
8956: dimension9 = profile3.Dimensions.AddCircularDiameter(arc8)
8957: stepName = "profile3.Lines2d.AddBy2Points"
8958: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.015, 0.0, 0), Coordinate(profile3, 0.005, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
8959: stepName = "profile3.Dimensions.Constraint"
8960: profile3.Dimensions.Constraint = False
8961: stepName = "profile3.Dimensions.AddLength"
8962: dimension11 = profile3.Dimensions.AddLength(line10)
8963: stepName = "profile3.Lines2d.AddBy2Points"
8964: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
8965: stepName = "profile3.Dimensions.Constraint"
8966: profile3.Dimensions.Constraint = False
8967: stepName = "profile3.Dimensions.AddLength"
8968: dimension13 = profile3.Dimensions.AddLength(line12)
8969: stepName = "profile3.Relations2d.AddKeypoint"
8970: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
8971: stepName = "profile3.Relations2d.AddKeypoint"
8972: profile3.Relations2d.AddKeypoint(line6, 1, arc8, 1)
8973: stepName = "profile3.Relations2d.AddKeypoint"
8974: profile3.Relations2d.AddKeypoint(arc8, 2, line10, 0)
8975: stepName = "profile3.Relations2d.AddKeypoint"
8976: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
8977: stepName = "profile3.Relations2d.AddFix"
8978: profile3.Relations2d.AddFix(line4)
8979: stepName = "profile3.End"
8980: validation14 = profile3.[End](12)
8981: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
8982: stepName = "profile3.Visible"
8983: profile3.Visible = False
8984: stepName = "helpers.BodyVolume"
8985: volume15 = BodyVolume(doc)
8986: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8987: array157 = TypedArray("Profile", New Object() {profile3})
8988: model = doc.Models.AddFiniteExtrudedProtrusion(1, array157, PlaneSide(plane1, 2, 2), 0.01)
8989: stepName = "helpers.CheckFeature"
8990: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8991: stepName = "model.ExtrudedProtrusions.Item"
8992: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "X09a"
8994: stepName = "helpers.BasePlane"
8995: plane1 = BasePlane(doc, "XY")
8996: stepName = "doc.ProfileSets.Add"
8997: ps2 = doc.ProfileSets.Add()
8998: stepName = "ps2.Profiles.Add"
8999: profile3 = ps2.Profiles.Add(plane1)
9000: stepName = "profile3.BSplineCurves2d.AddByPointsWithCloseOption"
9001: array158 = TypedArray("Double", New Object() {Coordinate(profile3, -0.02, 0.0, 0.0, 0), Coordinate(profile3, -0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.0, -0.01, 0.0, 0), Coordinate(profile3, 0.0, -0.01, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1)})
9002: spline4 = profile3.BSplineCurves2d.AddByPointsWithCloseOption(4, 4, array158, True)
9003: stepName = "profile3.End"
9004: validation5 = profile3.[End](12)
9005: If CInt(validation5) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation5))
9006: stepName = "profile3.Visible"
9007: profile3.Visible = False
9008: stepName = "helpers.BodyVolume"
9009: volume6 = BodyVolume(doc)
9010: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9011: array159 = TypedArray("Profile", New Object() {profile3})
9012: model = doc.Models.AddFiniteExtrudedProtrusion(1, array159, PlaneSide(plane1, 2, 2), 0.005)
9013: stepName = "helpers.CheckFeature"
9014: CheckFeature(doc, model, volume6, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9015: stepName = "model.ExtrudedProtrusions.Item"
9016: feature7 = model.ExtrudedProtrusions.Item(1)
            Case "X10a"
9018: stepName = "helpers.BasePlane"
9019: plane1 = BasePlane(doc, "XY")
9020: stepName = "doc.ProfileSets.Add"
9021: ps2 = doc.ProfileSets.Add()
9022: stepName = "ps2.Profiles.Add"
9023: profile3 = ps2.Profiles.Add(plane1)
9024: stepName = "profile3.Circles2d.AddByCenterRadius"
9025: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
9026: stepName = "profile3.Relations2d.AddFix"
9027: profile3.Relations2d.AddFix(circle4)
9028: stepName = "profile3.Dimensions.Constraint"
9029: profile3.Dimensions.Constraint = False
9030: stepName = "profile3.Dimensions.AddCircularDiameter"
9031: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
9032: stepName = "profile3.Lines2d.AddBy2Points"
9033: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
9034: stepName = "profile3.SetAxisOfRevolution"
9035: axis7 = profile3.SetAxisOfRevolution(axisline6)
9036: stepName = "profile3.End"
9037: validation8 = profile3.[End](12)
9038: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9039: stepName = "profile3.Visible"
9040: profile3.Visible = False
9041: stepName = "helpers.BodyVolume"
9042: volume9 = BodyVolume(doc)
9043: stepName = "doc.Models.AddFiniteBaseHelix"
9044: array160 = TypedArray("Profile", New Object() {profile3})
9045: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array160, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
9046: stepName = "helpers.CheckFeature"
9047: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10b"
9049: stepName = "helpers.BasePlane"
9050: plane1 = BasePlane(doc, "XY")
9051: stepName = "doc.ProfileSets.Add"
9052: ps2 = doc.ProfileSets.Add()
9053: stepName = "ps2.Profiles.Add"
9054: profile3 = ps2.Profiles.Add(plane1)
9055: stepName = "profile3.Circles2d.AddByCenterRadius"
9056: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
9057: stepName = "profile3.Relations2d.AddFix"
9058: profile3.Relations2d.AddFix(circle4)
9059: stepName = "profile3.Dimensions.Constraint"
9060: profile3.Dimensions.Constraint = False
9061: stepName = "profile3.Dimensions.AddCircularDiameter"
9062: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
9063: stepName = "profile3.Lines2d.AddBy2Points"
9064: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
9065: stepName = "profile3.SetAxisOfRevolution"
9066: axis7 = profile3.SetAxisOfRevolution(axisline6)
9067: stepName = "profile3.End"
9068: validation8 = profile3.[End](12)
9069: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9070: stepName = "profile3.Visible"
9071: profile3.Visible = False
9072: stepName = "helpers.BodyVolume"
9073: volume9 = BodyVolume(doc)
9074: stepName = "doc.Models.AddFiniteBaseHelix"
9075: array161 = TypedArray("Profile", New Object() {profile3})
9076: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igEnd"), 1, array161, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
9077: stepName = "helpers.CheckFeature"
9078: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10c"
9080: stepName = "helpers.BasePlane"
9081: plane1 = BasePlane(doc, "XY")
9082: stepName = "doc.ProfileSets.Add"
9083: ps2 = doc.ProfileSets.Add()
9084: stepName = "ps2.Profiles.Add"
9085: profile3 = ps2.Profiles.Add(plane1)
9086: stepName = "profile3.Circles2d.AddByCenterRadius"
9087: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
9088: stepName = "profile3.Relations2d.AddFix"
9089: profile3.Relations2d.AddFix(circle4)
9090: stepName = "profile3.Dimensions.Constraint"
9091: profile3.Dimensions.Constraint = False
9092: stepName = "profile3.Dimensions.AddCircularDiameter"
9093: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
9094: stepName = "profile3.Lines2d.AddBy2Points"
9095: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
9096: stepName = "profile3.SetAxisOfRevolution"
9097: axis7 = profile3.SetAxisOfRevolution(axisline6)
9098: stepName = "profile3.End"
9099: validation8 = profile3.[End](12)
9100: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9101: stepName = "profile3.Visible"
9102: profile3.Visible = False
9103: stepName = "helpers.BodyVolume"
9104: volume9 = BodyVolume(doc)
9105: stepName = "doc.Models.AddFiniteBaseHelix"
9106: array162 = TypedArray("Profile", New Object() {profile3})
9107: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array162, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igLeft"))
9108: stepName = "helpers.CheckFeature"
9109: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10d"
9111: stepName = "helpers.BasePlane"
9112: plane1 = BasePlane(doc, "XY")
9113: stepName = "doc.ProfileSets.Add"
9114: ps2 = doc.ProfileSets.Add()
9115: stepName = "ps2.Profiles.Add"
9116: profile3 = ps2.Profiles.Add(plane1)
9117: stepName = "profile3.Circles2d.AddByCenterRadius"
9118: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
9119: stepName = "profile3.Relations2d.AddFix"
9120: profile3.Relations2d.AddFix(circle4)
9121: stepName = "profile3.Dimensions.Constraint"
9122: profile3.Dimensions.Constraint = False
9123: stepName = "profile3.Dimensions.AddCircularDiameter"
9124: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
9125: stepName = "profile3.Lines2d.AddBy2Points"
9126: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
9127: stepName = "profile3.SetAxisOfRevolution"
9128: axis7 = profile3.SetAxisOfRevolution(axisline6)
9129: stepName = "profile3.End"
9130: validation8 = profile3.[End](12)
9131: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9132: stepName = "profile3.Visible"
9133: profile3.Visible = False
9134: stepName = "helpers.BodyVolume"
9135: volume9 = BodyVolume(doc)
9136: stepName = "doc.Models.AddFiniteBaseHelix"
9137: array163 = TypedArray("Profile", New Object() {profile3})
9138: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array163, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
9139: stepName = "helpers.CheckFeature"
9140: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10e"
9142: stepName = "helpers.BasePlane"
9143: plane1 = BasePlane(doc, "XY")
9144: stepName = "doc.ProfileSets.Add"
9145: ps2 = doc.ProfileSets.Add()
9146: stepName = "ps2.Profiles.Add"
9147: profile3 = ps2.Profiles.Add(plane1)
9148: stepName = "profile3.Circles2d.AddByCenterRadius"
9149: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
9150: stepName = "profile3.Relations2d.AddFix"
9151: profile3.Relations2d.AddFix(circle4)
9152: stepName = "profile3.Dimensions.Constraint"
9153: profile3.Dimensions.Constraint = False
9154: stepName = "profile3.Dimensions.AddCircularDiameter"
9155: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
9156: stepName = "profile3.Lines2d.AddBy2Points"
9157: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
9158: stepName = "profile3.SetAxisOfRevolution"
9159: axis7 = profile3.SetAxisOfRevolution(axisline6)
9160: stepName = "profile3.End"
9161: validation8 = profile3.[End](12)
9162: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9163: stepName = "profile3.Visible"
9164: profile3.Visible = False
9165: stepName = "helpers.BodyVolume"
9166: volume9 = BodyVolume(doc)
9167: stepName = "doc.Models.AddFiniteBaseHelix"
9168: array164 = TypedArray("Profile", New Object() {profile3})
9169: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array164, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4.0, ApiConstant("FeaturePropertyConstants", "igRight"))
9170: stepName = "helpers.CheckFeature"
9171: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10g"
9173: stepName = "helpers.BasePlane"
9174: plane1 = BasePlane(doc, "XY")
9175: stepName = "doc.ProfileSets.Add"
9176: ps2 = doc.ProfileSets.Add()
9177: stepName = "ps2.Profiles.Add"
9178: profile3 = ps2.Profiles.Add(plane1)
9179: stepName = "profile3.Circles2d.AddByCenterRadius"
9180: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.008, -0.006, 0.0, 0), Coordinate(profile3, 0.008, -0.006, 0.0, 1), 0.001)
9181: stepName = "profile3.Relations2d.AddFix"
9182: profile3.Relations2d.AddFix(circle4)
9183: stepName = "profile3.Dimensions.Constraint"
9184: profile3.Dimensions.Constraint = False
9185: stepName = "profile3.Dimensions.AddCircularDiameter"
9186: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
9187: stepName = "profile3.Lines2d.AddBy2Points"
9188: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.04, 0.0, 0), Coordinate(profile3, 0.03, 0.04, 0.0, 1))
9189: stepName = "profile3.ToggleConstruction"
9190: profile3.ToggleConstruction(line6)
9191: stepName = "profile3.Relations2d.AddFix"
9192: profile3.Relations2d.AddFix(line6)
9193: stepName = "profile3.SetAxisOfRevolution"
9194: axis7 = profile3.SetAxisOfRevolution(line6)
9195: stepName = "profile3.End"
9196: validation8 = profile3.[End](1)
9197: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9198: stepName = "profile3.Visible"
9199: profile3.Visible = False
9200: stepName = "helpers.BodyVolume"
9201: volume9 = BodyVolume(doc)
9202: stepName = "doc.Models.AddFiniteBaseHelix"
9203: array165 = TypedArray("Profile", New Object() {profile3})
9204: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array165, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
9205: stepName = "helpers.CheckFeature"
9206: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X11a"
9208: stepName = "helpers.BasePlane"
9209: plane1 = BasePlane(doc, "XY")
9210: stepName = "doc.ProfileSets.Add"
9211: ps2 = doc.ProfileSets.Add()
9212: stepName = "ps2.Profiles.Add"
9213: profile3 = ps2.Profiles.Add(plane1)
9214: stepName = "profile3.Lines2d.AddBy2Points"
9215: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
9216: stepName = "profile3.Dimensions.Constraint"
9217: profile3.Dimensions.Constraint = False
9218: stepName = "profile3.Dimensions.AddLength"
9219: dimension5 = profile3.Dimensions.AddLength(line4)
9220: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
9221: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
9222: stepName = "profile3.Dimensions.Constraint"
9223: profile3.Dimensions.Constraint = False
9224: stepName = "profile3.Dimensions.AddCircularDiameter"
9225: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
9226: stepName = "profile3.Relations2d.AddKeypoint"
9227: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
9228: stepName = "profile3.Relations2d.AddFix"
9229: profile3.Relations2d.AddFix(line4)
9230: stepName = "profile3.End"
9231: validation8 = profile3.[End](12)
9232: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9233: stepName = "profile3.Visible"
9234: profile3.Visible = False
9235: stepName = "helpers.BodyVolume"
9236: volume9 = BodyVolume(doc)
9237: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9238: array166 = TypedArray("Profile", New Object() {profile3})
9239: model = doc.Models.AddFiniteExtrudedProtrusion(1, array166, PlaneSide(plane1, 2, 2), 0.03)
9240: stepName = "helpers.CheckFeature"
9241: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9242: stepName = "model.ExtrudedProtrusions.Item"
9243: feature10 = model.ExtrudedProtrusions.Item(1)
9244: stepName = "helpers.BasePlane"
9245: plane11 = BasePlane(doc, "XZ")
9246: stepName = "doc.RefPlanes.AddParallelByDistance"
9247: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 1, 2))
9248: stepName = "doc.ProfileSets.Add"
9249: ps13 = doc.ProfileSets.Add()
9250: stepName = "ps13.Profiles.Add"
9251: profile14 = ps13.Profiles.Add(plane12)
9252: stepName = "profile14.Lines2d.AddBy2Points"
9253: line15 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1))
9254: stepName = "profile14.Lines2d.AddBy2Points"
9255: line16 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1))
9256: stepName = "profile14.Lines2d.AddBy2Points"
9257: line17 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1))
9258: stepName = "profile14.Lines2d.AddBy2Points"
9259: line18 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1))
9260: stepName = "profile14.Relations2d.AddKeypoint"
9261: profile14.Relations2d.AddKeypoint(line15, 1, line16, 0)
9262: stepName = "profile14.Relations2d.AddKeypoint"
9263: profile14.Relations2d.AddKeypoint(line16, 1, line17, 0)
9264: stepName = "profile14.Relations2d.AddKeypoint"
9265: profile14.Relations2d.AddKeypoint(line17, 1, line18, 0)
9266: stepName = "profile14.Relations2d.AddKeypoint"
9267: profile14.Relations2d.AddKeypoint(line18, 1, line15, 0)
9268: stepName = "profile14.Relations2d.AddFix"
9269: profile14.Relations2d.AddFix(line15)
9270: stepName = "profile14.Relations2d.AddFix"
9271: profile14.Relations2d.AddFix(line17)
9272: stepName = "profile14.Dimensions.Constraint"
9273: profile14.Dimensions.Constraint = False
9274: stepName = "profile14.Dimensions.AddLength"
9275: dimension19 = profile14.Dimensions.AddLength(line15)
9276: stepName = "profile14.Dimensions.AddLength"
9277: dimension20 = profile14.Dimensions.AddLength(line16)
9278: stepName = "profile14.End"
9279: validation21 = profile14.[End](12)
9280: If CInt(validation21) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation21))
9281: stepName = "profile14.Visible"
9282: profile14.Visible = False
9283: stepName = "helpers.FaceAt"
9284: face23 = FaceAt(model, 0.0, 0.01, 0.015, 0, 1, 0)
9285: stepName = "helpers.FromToFace"
9286: feature22 = FromToFace(model, "ExtrudedProtrusions", profile14, plane12, face23, PlaneSide(plane12, 1, 1))
            Case "X11b"
9288: stepName = "helpers.BasePlane"
9289: plane1 = BasePlane(doc, "XY")
9290: stepName = "doc.ProfileSets.Add"
9291: ps2 = doc.ProfileSets.Add()
9292: stepName = "ps2.Profiles.Add"
9293: profile3 = ps2.Profiles.Add(plane1)
9294: stepName = "profile3.Lines2d.AddBy2Points"
9295: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
9296: stepName = "profile3.Dimensions.Constraint"
9297: profile3.Dimensions.Constraint = False
9298: stepName = "profile3.Dimensions.AddLength"
9299: dimension5 = profile3.Dimensions.AddLength(line4)
9300: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
9301: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
9302: stepName = "profile3.Dimensions.Constraint"
9303: profile3.Dimensions.Constraint = False
9304: stepName = "profile3.Dimensions.AddCircularDiameter"
9305: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
9306: stepName = "profile3.Relations2d.AddKeypoint"
9307: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
9308: stepName = "profile3.Relations2d.AddFix"
9309: profile3.Relations2d.AddFix(line4)
9310: stepName = "profile3.End"
9311: validation8 = profile3.[End](12)
9312: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9313: stepName = "profile3.Visible"
9314: profile3.Visible = False
9315: stepName = "helpers.BodyVolume"
9316: volume9 = BodyVolume(doc)
9317: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9318: array167 = TypedArray("Profile", New Object() {profile3})
9319: model = doc.Models.AddFiniteExtrudedProtrusion(1, array167, PlaneSide(plane1, 2, 2), 0.03)
9320: stepName = "helpers.CheckFeature"
9321: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9322: stepName = "model.ExtrudedProtrusions.Item"
9323: feature10 = model.ExtrudedProtrusions.Item(1)
9324: stepName = "helpers.BasePlane"
9325: plane11 = BasePlane(doc, "XZ")
9326: stepName = "doc.RefPlanes.AddParallelByDistance"
9327: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 1, 2))
9328: stepName = "doc.ProfileSets.Add"
9329: ps13 = doc.ProfileSets.Add()
9330: stepName = "ps13.Profiles.Add"
9331: profile14 = ps13.Profiles.Add(plane12)
9332: stepName = "profile14.Lines2d.AddBy2Points"
9333: line15 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1))
9334: stepName = "profile14.Lines2d.AddBy2Points"
9335: line16 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1))
9336: stepName = "profile14.Lines2d.AddBy2Points"
9337: line17 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1))
9338: stepName = "profile14.Lines2d.AddBy2Points"
9339: line18 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1))
9340: stepName = "profile14.Relations2d.AddKeypoint"
9341: profile14.Relations2d.AddKeypoint(line15, 1, line16, 0)
9342: stepName = "profile14.Relations2d.AddKeypoint"
9343: profile14.Relations2d.AddKeypoint(line16, 1, line17, 0)
9344: stepName = "profile14.Relations2d.AddKeypoint"
9345: profile14.Relations2d.AddKeypoint(line17, 1, line18, 0)
9346: stepName = "profile14.Relations2d.AddKeypoint"
9347: profile14.Relations2d.AddKeypoint(line18, 1, line15, 0)
9348: stepName = "profile14.Relations2d.AddFix"
9349: profile14.Relations2d.AddFix(line15)
9350: stepName = "profile14.Relations2d.AddFix"
9351: profile14.Relations2d.AddFix(line17)
9352: stepName = "profile14.Dimensions.Constraint"
9353: profile14.Dimensions.Constraint = False
9354: stepName = "profile14.Dimensions.AddLength"
9355: dimension19 = profile14.Dimensions.AddLength(line15)
9356: stepName = "profile14.Dimensions.AddLength"
9357: dimension20 = profile14.Dimensions.AddLength(line16)
9358: stepName = "profile14.End"
9359: validation21 = profile14.[End](12)
9360: If CInt(validation21) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation21))
9361: stepName = "profile14.Visible"
9362: profile14.Visible = False
9363: stepName = "helpers.FaceAt"
9364: face23 = FaceAt(model, 0.0, 0.0, 0.015, 0, -1, 0)
9365: stepName = "helpers.FromToFace"
9366: feature22 = FromToFace(model, "ExtrudedProtrusions", profile14, plane12, face23, PlaneSide(plane12, 1, 1))
            Case "X12a"
9368: stepName = "helpers.BasePlane"
9369: plane1 = BasePlane(doc, "XY")
9370: stepName = "doc.ProfileSets.Add"
9371: ps2 = doc.ProfileSets.Add()
9372: stepName = "ps2.Profiles.Add"
9373: profile3 = ps2.Profiles.Add(plane1)
9374: stepName = "profile3.Lines2d.AddBy2Points"
9375: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
9376: stepName = "profile3.Lines2d.AddBy2Points"
9377: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
9378: stepName = "profile3.Lines2d.AddBy2Points"
9379: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
9380: stepName = "profile3.Lines2d.AddBy2Points"
9381: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
9382: stepName = "profile3.Relations2d.AddKeypoint"
9383: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
9384: stepName = "profile3.Relations2d.AddKeypoint"
9385: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
9386: stepName = "profile3.Relations2d.AddKeypoint"
9387: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
9388: stepName = "profile3.Relations2d.AddKeypoint"
9389: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
9390: stepName = "profile3.Relations2d.AddFix"
9391: profile3.Relations2d.AddFix(line4)
9392: stepName = "profile3.Relations2d.AddFix"
9393: profile3.Relations2d.AddFix(line6)
9394: stepName = "profile3.Dimensions.Constraint"
9395: profile3.Dimensions.Constraint = False
9396: stepName = "profile3.Dimensions.AddLength"
9397: dimension8 = profile3.Dimensions.AddLength(line4)
9398: stepName = "profile3.Dimensions.AddLength"
9399: dimension9 = profile3.Dimensions.AddLength(line5)
9400: stepName = "profile3.End"
9401: validation10 = profile3.[End](12)
9402: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
9403: stepName = "profile3.Visible"
9404: profile3.Visible = False
9405: stepName = "helpers.BodyVolume"
9406: volume11 = BodyVolume(doc)
9407: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9408: array168 = TypedArray("Profile", New Object() {profile3})
9409: model = doc.Models.AddFiniteExtrudedProtrusion(1, array168, PlaneSide(plane1, 2, 2), 0.005)
9410: stepName = "helpers.CheckFeature"
9411: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9412: stepName = "model.ExtrudedProtrusions.Item"
9413: feature12 = model.ExtrudedProtrusions.Item(1)
9414: stepName = "helpers.FaceAt"
9415: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
9416: stepName = "doc.RefPlanes.AddParallelByDistance"
9417: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
9418: stepName = "doc.ProfileSets.Add"
9419: ps15 = doc.ProfileSets.Add()
9420: stepName = "ps15.Profiles.Add"
9421: profile16 = ps15.Profiles.Add(plane14)
9422: stepName = "profile16.Holes2d.Add"
9423: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
9424: stepName = "profile16.End"
9425: validation18 = profile16.[End](1)
9426: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
9427: stepName = "profile16.Visible"
9428: profile16.Visible = False
9429: stepName = "doc.HoleDataCollection.Add"
9430: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
9431: stepName = "helpers.BodyVolume"
9432: volume21 = BodyVolume(doc)
9433: stepName = "model.Holes.AddThroughAll"
9434: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
9435: stepName = "helpers.CheckFeature"
9436: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
9437: stepName = "helpers.BasePlane"
9438: plane22 = BasePlane(doc, "XY")
9439: stepName = "helpers.BodyVolume"
9440: volume24 = BodyVolume(doc)
9441: stepName = "model.Patterns.AddByRectangular"
9442: array169 = TypedArray("Hole", New Object() {hole20})
9443: pattern23 = model.Patterns.AddByRectangular(1, array169, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
9444: stepName = "helpers.CheckFeature"
9445: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "X12b"
9447: stepName = "helpers.BasePlane"
9448: plane1 = BasePlane(doc, "XY")
9449: stepName = "doc.ProfileSets.Add"
9450: ps2 = doc.ProfileSets.Add()
9451: stepName = "ps2.Profiles.Add"
9452: profile3 = ps2.Profiles.Add(plane1)
9453: stepName = "profile3.Lines2d.AddBy2Points"
9454: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
9455: stepName = "profile3.Lines2d.AddBy2Points"
9456: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
9457: stepName = "profile3.Lines2d.AddBy2Points"
9458: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
9459: stepName = "profile3.Lines2d.AddBy2Points"
9460: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
9461: stepName = "profile3.Relations2d.AddKeypoint"
9462: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
9463: stepName = "profile3.Relations2d.AddKeypoint"
9464: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
9465: stepName = "profile3.Relations2d.AddKeypoint"
9466: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
9467: stepName = "profile3.Relations2d.AddKeypoint"
9468: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
9469: stepName = "profile3.Relations2d.AddFix"
9470: profile3.Relations2d.AddFix(line4)
9471: stepName = "profile3.Relations2d.AddFix"
9472: profile3.Relations2d.AddFix(line6)
9473: stepName = "profile3.Dimensions.Constraint"
9474: profile3.Dimensions.Constraint = False
9475: stepName = "profile3.Dimensions.AddLength"
9476: dimension8 = profile3.Dimensions.AddLength(line4)
9477: stepName = "profile3.Dimensions.AddLength"
9478: dimension9 = profile3.Dimensions.AddLength(line5)
9479: stepName = "profile3.End"
9480: validation10 = profile3.[End](12)
9481: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
9482: stepName = "profile3.Visible"
9483: profile3.Visible = False
9484: stepName = "helpers.BodyVolume"
9485: volume11 = BodyVolume(doc)
9486: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9487: array170 = TypedArray("Profile", New Object() {profile3})
9488: model = doc.Models.AddFiniteExtrudedProtrusion(1, array170, PlaneSide(plane1, 2, 2), 0.005)
9489: stepName = "helpers.CheckFeature"
9490: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9491: stepName = "model.ExtrudedProtrusions.Item"
9492: feature12 = model.ExtrudedProtrusions.Item(1)
9493: stepName = "helpers.FaceAt"
9494: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
9495: stepName = "doc.RefPlanes.AddParallelByDistance"
9496: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
9497: stepName = "doc.ProfileSets.Add"
9498: ps15 = doc.ProfileSets.Add()
9499: stepName = "ps15.Profiles.Add"
9500: profile16 = ps15.Profiles.Add(plane14)
9501: stepName = "profile16.Holes2d.Add"
9502: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
9503: stepName = "profile16.End"
9504: validation18 = profile16.[End](1)
9505: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
9506: stepName = "profile16.Visible"
9507: profile16.Visible = False
9508: stepName = "doc.HoleDataCollection.Add"
9509: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
9510: stepName = "helpers.BodyVolume"
9511: volume21 = BodyVolume(doc)
9512: stepName = "model.Holes.AddThroughAll"
9513: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
9514: stepName = "helpers.CheckFeature"
9515: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
9516: stepName = "helpers.BasePlane"
9517: plane22 = BasePlane(doc, "XY")
9518: stepName = "helpers.BodyVolume"
9519: volume24 = BodyVolume(doc)
9520: stepName = "model.Patterns.AddByRectangular"
9521: array171 = TypedArray("Hole", New Object() {hole20})
9522: pattern23 = model.Patterns.AddByRectangular(1, array171, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 5)
9523: stepName = "helpers.CheckFeature"
9524: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
9525: stepName = "helpers.CheckHolePattern"
9526: CheckHolePattern(model, 0.004, -0.02, 0.0, 0.0, 0.01)
            Case "X12c"
9528: stepName = "helpers.BasePlane"
9529: plane1 = BasePlane(doc, "XY")
9530: stepName = "doc.ProfileSets.Add"
9531: ps2 = doc.ProfileSets.Add()
9532: stepName = "ps2.Profiles.Add"
9533: profile3 = ps2.Profiles.Add(plane1)
9534: stepName = "profile3.Lines2d.AddBy2Points"
9535: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
9536: stepName = "profile3.Lines2d.AddBy2Points"
9537: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
9538: stepName = "profile3.Lines2d.AddBy2Points"
9539: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
9540: stepName = "profile3.Lines2d.AddBy2Points"
9541: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
9542: stepName = "profile3.Relations2d.AddKeypoint"
9543: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
9544: stepName = "profile3.Relations2d.AddKeypoint"
9545: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
9546: stepName = "profile3.Relations2d.AddKeypoint"
9547: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
9548: stepName = "profile3.Relations2d.AddKeypoint"
9549: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
9550: stepName = "profile3.Relations2d.AddFix"
9551: profile3.Relations2d.AddFix(line4)
9552: stepName = "profile3.Relations2d.AddFix"
9553: profile3.Relations2d.AddFix(line6)
9554: stepName = "profile3.Dimensions.Constraint"
9555: profile3.Dimensions.Constraint = False
9556: stepName = "profile3.Dimensions.AddLength"
9557: dimension8 = profile3.Dimensions.AddLength(line4)
9558: stepName = "profile3.Dimensions.AddLength"
9559: dimension9 = profile3.Dimensions.AddLength(line5)
9560: stepName = "profile3.End"
9561: validation10 = profile3.[End](12)
9562: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
9563: stepName = "profile3.Visible"
9564: profile3.Visible = False
9565: stepName = "helpers.BodyVolume"
9566: volume11 = BodyVolume(doc)
9567: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9568: array172 = TypedArray("Profile", New Object() {profile3})
9569: model = doc.Models.AddFiniteExtrudedProtrusion(1, array172, PlaneSide(plane1, 2, 2), 0.005)
9570: stepName = "helpers.CheckFeature"
9571: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9572: stepName = "model.ExtrudedProtrusions.Item"
9573: feature12 = model.ExtrudedProtrusions.Item(1)
9574: stepName = "helpers.FaceAt"
9575: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
9576: stepName = "doc.RefPlanes.AddParallelByDistance"
9577: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
9578: stepName = "doc.ProfileSets.Add"
9579: ps15 = doc.ProfileSets.Add()
9580: stepName = "ps15.Profiles.Add"
9581: profile16 = ps15.Profiles.Add(plane14)
9582: stepName = "profile16.Holes2d.Add"
9583: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
9584: stepName = "profile16.End"
9585: validation18 = profile16.[End](1)
9586: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
9587: stepName = "profile16.Visible"
9588: profile16.Visible = False
9589: stepName = "doc.HoleDataCollection.Add"
9590: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
9591: stepName = "helpers.BodyVolume"
9592: volume21 = BodyVolume(doc)
9593: stepName = "model.Holes.AddThroughAll"
9594: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
9595: stepName = "helpers.CheckFeature"
9596: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
9597: stepName = "helpers.BasePlane"
9598: plane22 = BasePlane(doc, "XY")
9599: stepName = "helpers.BodyVolume"
9600: volume24 = BodyVolume(doc)
9601: stepName = "model.Patterns.AddByRectangular"
9602: array173 = TypedArray("Hole", New Object() {hole20})
9603: pattern23 = model.Patterns.AddByRectangular(1, array173, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 2)
9604: stepName = "helpers.CheckFeature"
9605: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
9606: stepName = "helpers.CheckHolePattern"
9607: CheckHolePattern(model, 0.004, 0.0, 0.02, -0.01, 0.0)
            Case "X13a"
9609: stepName = "helpers.BasePlane"
9610: plane1 = BasePlane(doc, "XZ")
9611: stepName = "doc.ProfileSets.Add"
9612: ps2 = doc.ProfileSets.Add()
9613: stepName = "ps2.Profiles.Add"
9614: profile3 = ps2.Profiles.Add(plane1)
9615: stepName = "profile3.Lines2d.AddBy2Points"
9616: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
9617: stepName = "profile3.Lines2d.AddBy2Points"
9618: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
9619: stepName = "profile3.Lines2d.AddBy2Points"
9620: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
9621: stepName = "profile3.Lines2d.AddBy2Points"
9622: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
9623: stepName = "profile3.Relations2d.AddKeypoint"
9624: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
9625: stepName = "profile3.Relations2d.AddKeypoint"
9626: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
9627: stepName = "profile3.Relations2d.AddKeypoint"
9628: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
9629: stepName = "profile3.Relations2d.AddKeypoint"
9630: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
9631: stepName = "profile3.Relations2d.AddFix"
9632: profile3.Relations2d.AddFix(line4)
9633: stepName = "profile3.Relations2d.AddFix"
9634: profile3.Relations2d.AddFix(line6)
9635: stepName = "profile3.Dimensions.Constraint"
9636: profile3.Dimensions.Constraint = False
9637: stepName = "profile3.Dimensions.AddLength"
9638: dimension8 = profile3.Dimensions.AddLength(line4)
9639: stepName = "profile3.Dimensions.AddLength"
9640: dimension9 = profile3.Dimensions.AddLength(line5)
9641: stepName = "profile3.End"
9642: validation10 = profile3.[End](12)
9643: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
9644: stepName = "profile3.Visible"
9645: profile3.Visible = False
9646: stepName = "profile3.Lines2d.AddBy2Points"
9647: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
9648: stepName = "profile3.SetAxisOfRevolution"
9649: axis12 = profile3.SetAxisOfRevolution(axisline11)
9650: stepName = "helpers.BodyVolume"
9651: volume13 = BodyVolume(doc)
9652: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
9653: array174 = TypedArray("Profile", New Object() {profile3})
9654: model = doc.Models.AddFiniteRevolvedProtrusion(1, array174, axis12, 2, 4.71238898038469)
9655: stepName = "helpers.CheckFeature"
9656: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
9657: stepName = "model.RevolvedProtrusions.Item"
9658: feature14 = model.RevolvedProtrusions.Item(1)
            Case "X13b"
9660: stepName = "helpers.BasePlane"
9661: plane1 = BasePlane(doc, "XZ")
9662: stepName = "doc.ProfileSets.Add"
9663: ps2 = doc.ProfileSets.Add()
9664: stepName = "ps2.Profiles.Add"
9665: profile3 = ps2.Profiles.Add(plane1)
9666: stepName = "profile3.Lines2d.AddBy2Points"
9667: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
9668: stepName = "profile3.Lines2d.AddBy2Points"
9669: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
9670: stepName = "profile3.Lines2d.AddBy2Points"
9671: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
9672: stepName = "profile3.Lines2d.AddBy2Points"
9673: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
9674: stepName = "profile3.Relations2d.AddKeypoint"
9675: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
9676: stepName = "profile3.Relations2d.AddKeypoint"
9677: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
9678: stepName = "profile3.Relations2d.AddKeypoint"
9679: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
9680: stepName = "profile3.Relations2d.AddKeypoint"
9681: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
9682: stepName = "profile3.Relations2d.AddFix"
9683: profile3.Relations2d.AddFix(line4)
9684: stepName = "profile3.Relations2d.AddFix"
9685: profile3.Relations2d.AddFix(line6)
9686: stepName = "profile3.Dimensions.Constraint"
9687: profile3.Dimensions.Constraint = False
9688: stepName = "profile3.Dimensions.AddLength"
9689: dimension8 = profile3.Dimensions.AddLength(line4)
9690: stepName = "profile3.Dimensions.AddLength"
9691: dimension9 = profile3.Dimensions.AddLength(line5)
9692: stepName = "profile3.End"
9693: validation10 = profile3.[End](12)
9694: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
9695: stepName = "profile3.Visible"
9696: profile3.Visible = False
9697: stepName = "profile3.Lines2d.AddBy2Points"
9698: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
9699: stepName = "profile3.SetAxisOfRevolution"
9700: axis12 = profile3.SetAxisOfRevolution(axisline11)
9701: stepName = "helpers.BodyVolume"
9702: volume13 = BodyVolume(doc)
9703: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
9704: array175 = TypedArray("Profile", New Object() {profile3})
9705: model = doc.Models.AddFiniteRevolvedProtrusion(1, array175, axis12, 1, 4.71238898038469)
9706: stepName = "helpers.CheckFeature"
9707: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
9708: stepName = "model.RevolvedProtrusions.Item"
9709: feature14 = model.RevolvedProtrusions.Item(1)
            Case "X14a"
9711: stepName = "helpers.BasePlane"
9712: plane1 = BasePlane(doc, "XY")
9713: stepName = "doc.ProfileSets.Add"
9714: ps2 = doc.ProfileSets.Add()
9715: stepName = "ps2.Profiles.Add"
9716: profile3 = ps2.Profiles.Add(plane1)
9717: stepName = "profile3.Lines2d.AddBy2Points"
9718: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
9719: stepName = "profile3.Lines2d.AddBy2Points"
9720: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
9721: stepName = "profile3.Lines2d.AddBy2Points"
9722: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
9723: stepName = "profile3.Lines2d.AddBy2Points"
9724: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
9725: stepName = "profile3.Relations2d.AddKeypoint"
9726: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
9727: stepName = "profile3.Relations2d.AddKeypoint"
9728: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
9729: stepName = "profile3.Relations2d.AddKeypoint"
9730: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
9731: stepName = "profile3.Relations2d.AddKeypoint"
9732: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
9733: stepName = "profile3.Relations2d.AddFix"
9734: profile3.Relations2d.AddFix(line4)
9735: stepName = "profile3.Relations2d.AddFix"
9736: profile3.Relations2d.AddFix(line6)
9737: stepName = "profile3.Dimensions.Constraint"
9738: profile3.Dimensions.Constraint = False
9739: stepName = "profile3.Dimensions.AddLength"
9740: dimension8 = profile3.Dimensions.AddLength(line4)
9741: stepName = "profile3.Dimensions.AddLength"
9742: dimension9 = profile3.Dimensions.AddLength(line5)
9743: stepName = "profile3.End"
9744: validation10 = profile3.[End](12)
9745: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
9746: stepName = "profile3.Visible"
9747: profile3.Visible = False
9748: stepName = "helpers.BodyVolume"
9749: volume11 = BodyVolume(doc)
9750: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9751: array176 = TypedArray("Profile", New Object() {profile3})
9752: model = doc.Models.AddFiniteExtrudedProtrusion(1, array176, PlaneSide(plane1, 2, 2), 0.01)
9753: stepName = "helpers.CheckFeature"
9754: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9755: stepName = "model.ExtrudedProtrusions.Item"
9756: feature12 = model.ExtrudedProtrusions.Item(1)
9757: stepName = "helpers.FaceAt"
9758: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
9759: stepName = "doc.RefPlanes.AddParallelByDistance"
9760: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
9761: stepName = "doc.ProfileSets.Add"
9762: ps15 = doc.ProfileSets.Add()
9763: stepName = "ps15.Profiles.Add"
9764: profile16 = ps15.Profiles.Add(plane14)
9765: stepName = "profile16.Lines2d.AddBy2Points"
9766: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
9767: stepName = "profile16.Lines2d.AddBy2Points"
9768: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
9769: stepName = "profile16.Lines2d.AddBy2Points"
9770: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
9771: stepName = "profile16.Lines2d.AddBy2Points"
9772: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
9773: stepName = "profile16.Relations2d.AddKeypoint"
9774: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
9775: stepName = "profile16.Relations2d.AddKeypoint"
9776: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
9777: stepName = "profile16.Relations2d.AddKeypoint"
9778: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
9779: stepName = "profile16.Relations2d.AddKeypoint"
9780: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
9781: stepName = "profile16.Relations2d.AddFix"
9782: profile16.Relations2d.AddFix(line17)
9783: stepName = "profile16.Relations2d.AddFix"
9784: profile16.Relations2d.AddFix(line19)
9785: stepName = "profile16.Dimensions.Constraint"
9786: profile16.Dimensions.Constraint = False
9787: stepName = "profile16.Dimensions.AddLength"
9788: dimension21 = profile16.Dimensions.AddLength(line17)
9789: stepName = "profile16.Dimensions.AddLength"
9790: dimension22 = profile16.Dimensions.AddLength(line18)
9791: stepName = "profile16.End"
9792: validation23 = profile16.[End](1)
9793: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
9794: stepName = "profile16.Visible"
9795: profile16.Visible = False
9796: stepName = "helpers.BodyVolume"
9797: volume25 = BodyVolume(doc)
9798: stepName = "model.ExtrudedProtrusions.AddFinite"
9799: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
9800: stepName = "helpers.CheckFeature"
9801: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
9802: stepName = "helpers.EdgeAt"
9803: edge26 = EdgeAt(model, -0.0025, 0.0175, 0.0025, 1)
9804: stepName = "helpers.EdgeAt"
9805: edge27 = EdgeAt(model, -0.0025, 0.0175, 0.0075, 1)
9806: stepName = "helpers.EdgeAt"
9807: edge28 = EdgeAt(model, 0.0025, 0.0175, 0.0025, 1)
9808: stepName = "helpers.EdgeAt"
9809: edge29 = EdgeAt(model, 0.0025, 0.0175, 0.0075, 1)
9810: stepName = "helpers.BodyVolume"
9811: volume31 = BodyVolume(doc)
9812: stepName = "model.Rounds.Add"
9813: array177 = TypedArray("Edge", New Object() {edge26, edge27, edge28, edge29})
9814: array178 = TypedArray("Double", New Object() {0.001, 0.001, 0.001, 0.001})
9815: round30 = model.Rounds.Add(4, array177, array178)
9816: stepName = "helpers.CheckFeature"
9817: CheckFeature(doc, round30, volume31, "change", "model.Rounds.Add", False)
9818: stepName = "helpers.BasePlane"
9819: plane32 = BasePlane(doc, "XZ")
9820: stepName = "helpers.BodyVolume"
9821: volume34 = BodyVolume(doc)
9822: stepName = "model.MirrorCopies.Add"
9823: array179 = TypedArray("Object", New Object() {feature24, round30})
9824: mirror33 = model.MirrorCopies.Add(plane32, 2, array179)
9825: stepName = "helpers.CheckFeature"
9826: CheckFeature(doc, mirror33, volume34, "change", "model.MirrorCopies.Add", False)
            Case "X14b"
9828: stepName = "helpers.BasePlane"
9829: plane1 = BasePlane(doc, "XY")
9830: stepName = "doc.ProfileSets.Add"
9831: ps2 = doc.ProfileSets.Add()
9832: stepName = "ps2.Profiles.Add"
9833: profile3 = ps2.Profiles.Add(plane1)
9834: stepName = "profile3.Lines2d.AddBy2Points"
9835: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
9836: stepName = "profile3.Lines2d.AddBy2Points"
9837: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
9838: stepName = "profile3.Lines2d.AddBy2Points"
9839: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
9840: stepName = "profile3.Lines2d.AddBy2Points"
9841: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
9842: stepName = "profile3.Relations2d.AddKeypoint"
9843: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
9844: stepName = "profile3.Relations2d.AddKeypoint"
9845: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
9846: stepName = "profile3.Relations2d.AddKeypoint"
9847: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
9848: stepName = "profile3.Relations2d.AddKeypoint"
9849: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
9850: stepName = "profile3.Relations2d.AddFix"
9851: profile3.Relations2d.AddFix(line4)
9852: stepName = "profile3.Relations2d.AddFix"
9853: profile3.Relations2d.AddFix(line6)
9854: stepName = "profile3.Dimensions.Constraint"
9855: profile3.Dimensions.Constraint = False
9856: stepName = "profile3.Dimensions.AddLength"
9857: dimension8 = profile3.Dimensions.AddLength(line4)
9858: stepName = "profile3.Dimensions.AddLength"
9859: dimension9 = profile3.Dimensions.AddLength(line5)
9860: stepName = "profile3.End"
9861: validation10 = profile3.[End](12)
9862: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
9863: stepName = "profile3.Visible"
9864: profile3.Visible = False
9865: stepName = "helpers.BodyVolume"
9866: volume11 = BodyVolume(doc)
9867: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9868: array180 = TypedArray("Profile", New Object() {profile3})
9869: model = doc.Models.AddFiniteExtrudedProtrusion(1, array180, PlaneSide(plane1, 2, 2), 0.01)
9870: stepName = "helpers.CheckFeature"
9871: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9872: stepName = "model.ExtrudedProtrusions.Item"
9873: feature12 = model.ExtrudedProtrusions.Item(1)
9874: stepName = "helpers.FaceAt"
9875: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
9876: stepName = "doc.RefPlanes.AddParallelByDistance"
9877: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
9878: stepName = "doc.ProfileSets.Add"
9879: ps15 = doc.ProfileSets.Add()
9880: stepName = "ps15.Profiles.Add"
9881: profile16 = ps15.Profiles.Add(plane14)
9882: stepName = "profile16.Lines2d.AddBy2Points"
9883: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
9884: stepName = "profile16.Lines2d.AddBy2Points"
9885: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
9886: stepName = "profile16.Lines2d.AddBy2Points"
9887: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
9888: stepName = "profile16.Lines2d.AddBy2Points"
9889: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
9890: stepName = "profile16.Relations2d.AddKeypoint"
9891: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
9892: stepName = "profile16.Relations2d.AddKeypoint"
9893: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
9894: stepName = "profile16.Relations2d.AddKeypoint"
9895: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
9896: stepName = "profile16.Relations2d.AddKeypoint"
9897: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
9898: stepName = "profile16.Relations2d.AddFix"
9899: profile16.Relations2d.AddFix(line17)
9900: stepName = "profile16.Relations2d.AddFix"
9901: profile16.Relations2d.AddFix(line19)
9902: stepName = "profile16.Dimensions.Constraint"
9903: profile16.Dimensions.Constraint = False
9904: stepName = "profile16.Dimensions.AddLength"
9905: dimension21 = profile16.Dimensions.AddLength(line17)
9906: stepName = "profile16.Dimensions.AddLength"
9907: dimension22 = profile16.Dimensions.AddLength(line18)
9908: stepName = "profile16.End"
9909: validation23 = profile16.[End](1)
9910: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
9911: stepName = "profile16.Visible"
9912: profile16.Visible = False
9913: stepName = "helpers.BodyVolume"
9914: volume25 = BodyVolume(doc)
9915: stepName = "model.ExtrudedProtrusions.AddFinite"
9916: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
9917: stepName = "helpers.CheckFeature"
9918: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
9919: stepName = "helpers.EdgeAt"
9920: edge26 = EdgeAt(model, -0.0025, 0.0175, 0.0025, 1)
9921: stepName = "helpers.EdgeAt"
9922: edge27 = EdgeAt(model, -0.0025, 0.0175, 0.0075, 1)
9923: stepName = "helpers.EdgeAt"
9924: edge28 = EdgeAt(model, 0.0025, 0.0175, 0.0025, 1)
9925: stepName = "helpers.EdgeAt"
9926: edge29 = EdgeAt(model, 0.0025, 0.0175, 0.0075, 1)
9927: stepName = "helpers.BodyVolume"
9928: volume31 = BodyVolume(doc)
9929: stepName = "model.Rounds.Add"
9930: array181 = TypedArray("Edge", New Object() {edge26, edge27, edge28, edge29})
9931: array182 = TypedArray("Double", New Object() {0.001, 0.001, 0.001, 0.001})
9932: round30 = model.Rounds.Add(4, array181, array182)
9933: stepName = "helpers.CheckFeature"
9934: CheckFeature(doc, round30, volume31, "change", "model.Rounds.Add", False)
9935: stepName = "helpers.BasePlane"
9936: plane32 = BasePlane(doc, "XZ")
9937: stepName = "helpers.BodyVolume"
9938: volume34 = BodyVolume(doc)
9939: stepName = "model.MirrorCopies.Add"
9940: array183 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
9941: mirror33 = model.MirrorCopies.Add(plane32, 1, array183)
9942: stepName = "helpers.CheckFeature"
9943: CheckFeature(doc, mirror33, volume34, "add", "model.MirrorCopies.Add", False)
            Case "X15a"
9945: stepName = "helpers.BasePlane"
9946: plane1 = BasePlane(doc, "XY")
9947: stepName = "doc.ProfileSets.Add"
9948: ps2 = doc.ProfileSets.Add()
9949: stepName = "ps2.Profiles.Add"
9950: profile3 = ps2.Profiles.Add(plane1)
9951: stepName = "profile3.Lines2d.AddBy2Points"
9952: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
9953: stepName = "profile3.Lines2d.AddBy2Points"
9954: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
9955: stepName = "profile3.Lines2d.AddBy2Points"
9956: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
9957: stepName = "profile3.Lines2d.AddBy2Points"
9958: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
9959: stepName = "profile3.Relations2d.AddKeypoint"
9960: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
9961: stepName = "profile3.Relations2d.AddKeypoint"
9962: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
9963: stepName = "profile3.Relations2d.AddKeypoint"
9964: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
9965: stepName = "profile3.Relations2d.AddKeypoint"
9966: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
9967: stepName = "profile3.Relations2d.AddFix"
9968: profile3.Relations2d.AddFix(line4)
9969: stepName = "profile3.Relations2d.AddFix"
9970: profile3.Relations2d.AddFix(line6)
9971: stepName = "profile3.Dimensions.Constraint"
9972: profile3.Dimensions.Constraint = False
9973: stepName = "profile3.Dimensions.AddLength"
9974: dimension8 = profile3.Dimensions.AddLength(line4)
9975: stepName = "profile3.Dimensions.AddLength"
9976: dimension9 = profile3.Dimensions.AddLength(line5)
9977: stepName = "profile3.End"
9978: validation10 = profile3.[End](12)
9979: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
9980: stepName = "profile3.Visible"
9981: profile3.Visible = False
9982: stepName = "helpers.BodyVolume"
9983: volume11 = BodyVolume(doc)
9984: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9985: array184 = TypedArray("Profile", New Object() {profile3})
9986: model = doc.Models.AddFiniteExtrudedProtrusion(1, array184, PlaneSide(plane1, 2, 2), 0.01)
9987: stepName = "helpers.CheckFeature"
9988: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9989: stepName = "model.ExtrudedProtrusions.Item"
9990: feature12 = model.ExtrudedProtrusions.Item(1)
9991: stepName = "helpers.EdgeAt"
9992: edge13 = EdgeAt(model, 0.01, 0.0, 0.01, 1)
9993: stepName = "helpers.BodyVolume"
9994: volume15 = BodyVolume(doc)
9995: stepName = "model.Chamfers.AddEqualSetback"
9996: array185 = TypedArray("Edge", New Object() {edge13})
9997: chamfer14 = model.Chamfers.AddEqualSetback(1, array185, 0.001)
9998: stepName = "helpers.CheckFeature"
9999: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
10000: stepName = "helpers.EdgeAt"
10001: edge16 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
10002: stepName = "helpers.BodyVolume"
10003: volume18 = BodyVolume(doc)
10004: stepName = "model.Rounds.Add"
10005: array186 = TypedArray("Edge", New Object() {edge16})
10006: array187 = TypedArray("Double", New Object() {0.002})
10007: round17 = model.Rounds.Add(1, array186, array187)
10008: stepName = "helpers.CheckFeature"
10009: CheckFeature(doc, round17, volume18, "change", "model.Rounds.Add", False)
            Case "X15b"
10011: stepName = "helpers.BasePlane"
10012: plane1 = BasePlane(doc, "XY")
10013: stepName = "doc.ProfileSets.Add"
10014: ps2 = doc.ProfileSets.Add()
10015: stepName = "ps2.Profiles.Add"
10016: profile3 = ps2.Profiles.Add(plane1)
10017: stepName = "profile3.Lines2d.AddBy2Points"
10018: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
10019: stepName = "profile3.Lines2d.AddBy2Points"
10020: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
10021: stepName = "profile3.Lines2d.AddBy2Points"
10022: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
10023: stepName = "profile3.Lines2d.AddBy2Points"
10024: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
10025: stepName = "profile3.Relations2d.AddKeypoint"
10026: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10027: stepName = "profile3.Relations2d.AddKeypoint"
10028: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10029: stepName = "profile3.Relations2d.AddKeypoint"
10030: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10031: stepName = "profile3.Relations2d.AddKeypoint"
10032: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10033: stepName = "profile3.Relations2d.AddFix"
10034: profile3.Relations2d.AddFix(line4)
10035: stepName = "profile3.Relations2d.AddFix"
10036: profile3.Relations2d.AddFix(line6)
10037: stepName = "profile3.Dimensions.Constraint"
10038: profile3.Dimensions.Constraint = False
10039: stepName = "profile3.Dimensions.AddLength"
10040: dimension8 = profile3.Dimensions.AddLength(line4)
10041: stepName = "profile3.Dimensions.AddLength"
10042: dimension9 = profile3.Dimensions.AddLength(line5)
10043: stepName = "profile3.End"
10044: validation10 = profile3.[End](12)
10045: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10046: stepName = "profile3.Visible"
10047: profile3.Visible = False
10048: stepName = "helpers.BodyVolume"
10049: volume11 = BodyVolume(doc)
10050: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10051: array188 = TypedArray("Profile", New Object() {profile3})
10052: model = doc.Models.AddFiniteExtrudedProtrusion(1, array188, PlaneSide(plane1, 2, 2), 0.01)
10053: stepName = "helpers.CheckFeature"
10054: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10055: stepName = "model.ExtrudedProtrusions.Item"
10056: feature12 = model.ExtrudedProtrusions.Item(1)
10057: stepName = "helpers.EdgeAt"
10058: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
10059: stepName = "helpers.BodyVolume"
10060: volume15 = BodyVolume(doc)
10061: stepName = "model.Rounds.Add"
10062: array189 = TypedArray("Edge", New Object() {edge13})
10063: array190 = TypedArray("Double", New Object() {0.002})
10064: round14 = model.Rounds.Add(1, array189, array190)
10065: stepName = "helpers.CheckFeature"
10066: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "E01a"
10068: stepName = "helpers.BasePlane"
10069: plane1 = BasePlane(doc, "XY")
10070: stepName = "doc.RefPlanes.AddParallelByDistance"
10071: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
10072: stepName = "helpers.BasePlane"
10073: plane3 = BasePlane(doc, "XY")
10074: stepName = "doc.RefPlanes.AddParallelByDistance"
10075: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
10076: stepName = "helpers.BasePlane"
10077: plane5 = BasePlane(doc, "XY")
10078: stepName = "doc.ProfileSets.Add"
10079: ps6 = doc.ProfileSets.Add()
10080: stepName = "ps6.Profiles.Add"
10081: profile7 = ps6.Profiles.Add(plane5)
10082: stepName = "profile7.Lines2d.AddBy2Points"
10083: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
10084: stepName = "profile7.Lines2d.AddBy2Points"
10085: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
10086: stepName = "profile7.Lines2d.AddBy2Points"
10087: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
10088: stepName = "profile7.Lines2d.AddBy2Points"
10089: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
10090: stepName = "profile7.Relations2d.AddKeypoint"
10091: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
10092: stepName = "profile7.Relations2d.AddKeypoint"
10093: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
10094: stepName = "profile7.Relations2d.AddKeypoint"
10095: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
10096: stepName = "profile7.Relations2d.AddKeypoint"
10097: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
10098: stepName = "profile7.Relations2d.AddFix"
10099: profile7.Relations2d.AddFix(line8)
10100: stepName = "profile7.Relations2d.AddFix"
10101: profile7.Relations2d.AddFix(line10)
10102: stepName = "profile7.Dimensions.Constraint"
10103: profile7.Dimensions.Constraint = False
10104: stepName = "profile7.Dimensions.AddLength"
10105: dimension12 = profile7.Dimensions.AddLength(line8)
10106: stepName = "profile7.Dimensions.AddLength"
10107: dimension13 = profile7.Dimensions.AddLength(line9)
10108: stepName = "profile7.End"
10109: validation14 = profile7.[End](12)
10110: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
10111: stepName = "profile7.Visible"
10112: profile7.Visible = False
10113: stepName = "helpers.BodyVolume"
10114: volume15 = BodyVolume(doc)
10115: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10116: array191 = TypedArray("Profile", New Object() {profile7})
10117: model = doc.Models.AddFiniteExtrudedProtrusion(1, array191, PlaneSide(plane5, 2, 2), 0.01)
10118: stepName = "helpers.CheckFeature"
10119: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10120: stepName = "model.ExtrudedProtrusions.Item"
10121: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01b"
10123: stepName = "helpers.BasePlane"
10124: plane1 = BasePlane(doc, "XY")
10125: stepName = "doc.RefPlanes.AddParallelByDistance"
10126: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
10127: stepName = "helpers.BasePlane"
10128: plane3 = BasePlane(doc, "XY")
10129: stepName = "doc.RefPlanes.AddParallelByDistance"
10130: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
10131: stepName = "helpers.BasePlane"
10132: plane5 = BasePlane(doc, "XY")
10133: stepName = "doc.ProfileSets.Add"
10134: ps6 = doc.ProfileSets.Add()
10135: stepName = "ps6.Profiles.Add"
10136: profile7 = ps6.Profiles.Add(plane5)
10137: stepName = "profile7.Lines2d.AddBy2Points"
10138: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
10139: stepName = "profile7.Lines2d.AddBy2Points"
10140: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
10141: stepName = "profile7.Lines2d.AddBy2Points"
10142: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
10143: stepName = "profile7.Lines2d.AddBy2Points"
10144: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
10145: stepName = "profile7.Relations2d.AddKeypoint"
10146: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
10147: stepName = "profile7.Relations2d.AddKeypoint"
10148: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
10149: stepName = "profile7.Relations2d.AddKeypoint"
10150: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
10151: stepName = "profile7.Relations2d.AddKeypoint"
10152: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
10153: stepName = "profile7.Relations2d.AddFix"
10154: profile7.Relations2d.AddFix(line8)
10155: stepName = "profile7.Relations2d.AddFix"
10156: profile7.Relations2d.AddFix(line10)
10157: stepName = "profile7.Dimensions.Constraint"
10158: profile7.Dimensions.Constraint = False
10159: stepName = "profile7.Dimensions.AddLength"
10160: dimension12 = profile7.Dimensions.AddLength(line8)
10161: stepName = "profile7.Dimensions.AddLength"
10162: dimension13 = profile7.Dimensions.AddLength(line9)
10163: stepName = "profile7.End"
10164: validation14 = profile7.[End](12)
10165: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
10166: stepName = "profile7.Visible"
10167: profile7.Visible = False
10168: stepName = "helpers.BodyVolume"
10169: volume15 = BodyVolume(doc)
10170: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10171: array192 = TypedArray("Profile", New Object() {profile7})
10172: model = doc.Models.AddFiniteExtrudedProtrusion(1, array192, PlaneSide(plane5, 2, 3), 0.01)
10173: stepName = "helpers.CheckFeature"
10174: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10175: stepName = "model.ExtrudedProtrusions.Item"
10176: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01c"
10178: stepName = "helpers.BasePlane"
10179: plane1 = BasePlane(doc, "XY")
10180: stepName = "doc.RefPlanes.AddParallelByDistance"
10181: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
10182: stepName = "helpers.BasePlane"
10183: plane3 = BasePlane(doc, "XY")
10184: stepName = "doc.RefPlanes.AddParallelByDistance"
10185: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
10186: stepName = "helpers.BasePlane"
10187: plane5 = BasePlane(doc, "XY")
10188: stepName = "doc.ProfileSets.Add"
10189: ps6 = doc.ProfileSets.Add()
10190: stepName = "ps6.Profiles.Add"
10191: profile7 = ps6.Profiles.Add(plane5)
10192: stepName = "profile7.Lines2d.AddBy2Points"
10193: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
10194: stepName = "profile7.Lines2d.AddBy2Points"
10195: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
10196: stepName = "profile7.Lines2d.AddBy2Points"
10197: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
10198: stepName = "profile7.Lines2d.AddBy2Points"
10199: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
10200: stepName = "profile7.Relations2d.AddKeypoint"
10201: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
10202: stepName = "profile7.Relations2d.AddKeypoint"
10203: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
10204: stepName = "profile7.Relations2d.AddKeypoint"
10205: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
10206: stepName = "profile7.Relations2d.AddKeypoint"
10207: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
10208: stepName = "profile7.Relations2d.AddFix"
10209: profile7.Relations2d.AddFix(line8)
10210: stepName = "profile7.Relations2d.AddFix"
10211: profile7.Relations2d.AddFix(line10)
10212: stepName = "profile7.Dimensions.Constraint"
10213: profile7.Dimensions.Constraint = False
10214: stepName = "profile7.Dimensions.AddLength"
10215: dimension12 = profile7.Dimensions.AddLength(line8)
10216: stepName = "profile7.Dimensions.AddLength"
10217: dimension13 = profile7.Dimensions.AddLength(line9)
10218: stepName = "profile7.End"
10219: validation14 = profile7.[End](12)
10220: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
10221: stepName = "profile7.Visible"
10222: profile7.Visible = False
10223: stepName = "helpers.BodyVolume"
10224: volume15 = BodyVolume(doc)
10225: stepName = "helpers.ExtrudeTwoSided"
10226: model = ExtrudeTwoSided(doc, profile7, 0.01, 0.004)
10227: stepName = "helpers.CheckFeature"
10228: CheckFeature(doc, model, volume15, "add", "two-sided extrusion", True)
10229: stepName = "model.ExtrudedProtrusions.Item"
10230: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01d"
10232: stepName = "helpers.BasePlane"
10233: plane1 = BasePlane(doc, "XY")
10234: stepName = "doc.RefPlanes.AddParallelByDistance"
10235: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
10236: stepName = "helpers.BasePlane"
10237: plane3 = BasePlane(doc, "XY")
10238: stepName = "doc.RefPlanes.AddParallelByDistance"
10239: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
10240: stepName = "helpers.BasePlane"
10241: plane5 = BasePlane(doc, "XY")
10242: stepName = "doc.ProfileSets.Add"
10243: ps6 = doc.ProfileSets.Add()
10244: stepName = "ps6.Profiles.Add"
10245: profile7 = ps6.Profiles.Add(plane5)
10246: stepName = "profile7.Lines2d.AddBy2Points"
10247: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
10248: stepName = "profile7.Lines2d.AddBy2Points"
10249: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
10250: stepName = "profile7.Lines2d.AddBy2Points"
10251: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
10252: stepName = "profile7.Lines2d.AddBy2Points"
10253: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
10254: stepName = "profile7.Relations2d.AddKeypoint"
10255: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
10256: stepName = "profile7.Relations2d.AddKeypoint"
10257: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
10258: stepName = "profile7.Relations2d.AddKeypoint"
10259: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
10260: stepName = "profile7.Relations2d.AddKeypoint"
10261: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
10262: stepName = "profile7.Relations2d.AddFix"
10263: profile7.Relations2d.AddFix(line8)
10264: stepName = "profile7.Relations2d.AddFix"
10265: profile7.Relations2d.AddFix(line10)
10266: stepName = "profile7.Dimensions.Constraint"
10267: profile7.Dimensions.Constraint = False
10268: stepName = "profile7.Dimensions.AddLength"
10269: dimension12 = profile7.Dimensions.AddLength(line8)
10270: stepName = "profile7.Dimensions.AddLength"
10271: dimension13 = profile7.Dimensions.AddLength(line9)
10272: stepName = "profile7.End"
10273: validation14 = profile7.[End](12)
10274: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
10275: stepName = "profile7.Visible"
10276: profile7.Visible = False
10277: stepName = "helpers.BasePlane"
10278: plane15 = BasePlane(doc, "XY")
10279: stepName = "doc.RefPlanes.AddParallelByDistance"
10280: plane16 = doc.RefPlanes.AddParallelByDistance(plane15, 0.012, PlaneSide(plane15, 2, 2))
10281: stepName = "helpers.BodyVolume"
10282: volume17 = BodyVolume(doc)
10283: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10284: array193 = TypedArray("Profile", New Object() {profile7})
10285: model = doc.Models.AddFiniteExtrudedProtrusion(1, array193, PlaneSide(plane5, 2, 2), 0.01, System.Reflection.Missing.Value, System.Reflection.Missing.Value, plane5, plane16)
10286: stepName = "helpers.CheckFeature"
10287: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10288: stepName = "model.ExtrudedProtrusions.Item"
10289: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "E01e"
10291: stepName = "helpers.BasePlane"
10292: plane1 = BasePlane(doc, "XY")
10293: stepName = "doc.RefPlanes.AddParallelByDistance"
10294: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
10295: stepName = "helpers.BasePlane"
10296: plane3 = BasePlane(doc, "XY")
10297: stepName = "doc.RefPlanes.AddParallelByDistance"
10298: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
10299: stepName = "helpers.BasePlane"
10300: plane5 = BasePlane(doc, "XY")
10301: stepName = "doc.ProfileSets.Add"
10302: ps6 = doc.ProfileSets.Add()
10303: stepName = "ps6.Profiles.Add"
10304: profile7 = ps6.Profiles.Add(plane5)
10305: stepName = "profile7.Lines2d.AddBy2Points"
10306: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
10307: stepName = "profile7.Lines2d.AddBy2Points"
10308: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
10309: stepName = "profile7.Lines2d.AddBy2Points"
10310: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
10311: stepName = "profile7.Lines2d.AddBy2Points"
10312: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
10313: stepName = "profile7.Relations2d.AddKeypoint"
10314: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
10315: stepName = "profile7.Relations2d.AddKeypoint"
10316: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
10317: stepName = "profile7.Relations2d.AddKeypoint"
10318: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
10319: stepName = "profile7.Relations2d.AddKeypoint"
10320: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
10321: stepName = "profile7.Relations2d.AddFix"
10322: profile7.Relations2d.AddFix(line8)
10323: stepName = "profile7.Relations2d.AddFix"
10324: profile7.Relations2d.AddFix(line10)
10325: stepName = "profile7.Dimensions.Constraint"
10326: profile7.Dimensions.Constraint = False
10327: stepName = "profile7.Dimensions.AddLength"
10328: dimension12 = profile7.Dimensions.AddLength(line8)
10329: stepName = "profile7.Dimensions.AddLength"
10330: dimension13 = profile7.Dimensions.AddLength(line9)
10331: stepName = "profile7.End"
10332: validation14 = profile7.[End](12)
10333: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
10334: stepName = "profile7.Visible"
10335: profile7.Visible = False
10336: stepName = "helpers.BasePlane"
10337: plane15 = BasePlane(doc, "XY")
10338: stepName = "doc.RefPlanes.AddParallelByDistance"
10339: plane16 = doc.RefPlanes.AddParallelByDistance(plane15, 0.012, PlaneSide(plane15, 2, 2))
10340: stepName = "helpers.BasePlane"
10341: plane17 = BasePlane(doc, "XY")
10342: stepName = "doc.RefPlanes.AddParallelByDistance"
10343: plane18 = doc.RefPlanes.AddParallelByDistance(plane17, 0.003, PlaneSide(plane17, 2, 1))
10344: stepName = "helpers.BodyVolume"
10345: volume19 = BodyVolume(doc)
10346: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10347: array194 = TypedArray("Profile", New Object() {profile7})
10348: model = doc.Models.AddFiniteExtrudedProtrusion(1, array194, PlaneSide(plane5, 2, 2), 0.01, System.Reflection.Missing.Value, System.Reflection.Missing.Value, plane18, plane16)
10349: stepName = "helpers.CheckFeature"
10350: CheckFeature(doc, model, volume19, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10351: stepName = "model.ExtrudedProtrusions.Item"
10352: feature20 = model.ExtrudedProtrusions.Item(1)
            Case "E01f"
10354: stepName = "helpers.BasePlane"
10355: plane1 = BasePlane(doc, "XY")
10356: stepName = "doc.RefPlanes.AddParallelByDistance"
10357: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
10358: stepName = "helpers.BasePlane"
10359: plane3 = BasePlane(doc, "XY")
10360: stepName = "doc.RefPlanes.AddParallelByDistance"
10361: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
10362: stepName = "helpers.BasePlane"
10363: plane5 = BasePlane(doc, "XY")
10364: stepName = "doc.ProfileSets.Add"
10365: ps6 = doc.ProfileSets.Add()
10366: stepName = "ps6.Profiles.Add"
10367: profile7 = ps6.Profiles.Add(plane5)
10368: stepName = "profile7.Lines2d.AddBy2Points"
10369: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
10370: stepName = "profile7.Lines2d.AddBy2Points"
10371: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
10372: stepName = "profile7.Lines2d.AddBy2Points"
10373: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
10374: stepName = "profile7.Lines2d.AddBy2Points"
10375: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
10376: stepName = "profile7.Relations2d.AddKeypoint"
10377: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
10378: stepName = "profile7.Relations2d.AddKeypoint"
10379: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
10380: stepName = "profile7.Relations2d.AddKeypoint"
10381: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
10382: stepName = "profile7.Relations2d.AddKeypoint"
10383: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
10384: stepName = "profile7.Relations2d.AddFix"
10385: profile7.Relations2d.AddFix(line8)
10386: stepName = "profile7.Relations2d.AddFix"
10387: profile7.Relations2d.AddFix(line10)
10388: stepName = "profile7.Dimensions.Constraint"
10389: profile7.Dimensions.Constraint = False
10390: stepName = "profile7.Dimensions.AddLength"
10391: dimension12 = profile7.Dimensions.AddLength(line8)
10392: stepName = "profile7.Dimensions.AddLength"
10393: dimension13 = profile7.Dimensions.AddLength(line9)
10394: stepName = "profile7.End"
10395: validation14 = profile7.[End](12)
10396: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
10397: stepName = "profile7.Visible"
10398: profile7.Visible = False
10399: stepName = "helpers.BodyVolume"
10400: volume15 = BodyVolume(doc)
10401: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10402: array195 = TypedArray("Profile", New Object() {profile7})
10403: model = doc.Models.AddFiniteExtrudedProtrusion(1, array195, PlaneSide(plane5, 2, 2), 0.01)
10404: stepName = "helpers.CheckFeature"
10405: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10406: stepName = "model.ExtrudedProtrusions.Item"
10407: feature16 = model.ExtrudedProtrusions.Item(1)
10408: stepName = "helpers.BodyVolume"
10409: volume17 = BodyVolume(doc)
10410: stepName = "helpers.TaperExtrusion"
10411: TaperExtrusion(doc, feature16, 0.08726646259971647, True)
10412: stepName = "helpers.CheckFeature"
10413: CheckFeature(doc, model, volume17, "change", "taper", True)
            Case "E02a"
10415: stepName = "helpers.BasePlane"
10416: plane1 = BasePlane(doc, "XY")
10417: stepName = "doc.ProfileSets.Add"
10418: ps2 = doc.ProfileSets.Add()
10419: stepName = "ps2.Profiles.Add"
10420: profile3 = ps2.Profiles.Add(plane1)
10421: stepName = "profile3.Lines2d.AddBy2Points"
10422: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
10423: stepName = "profile3.Lines2d.AddBy2Points"
10424: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
10425: stepName = "profile3.Lines2d.AddBy2Points"
10426: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
10427: stepName = "profile3.Lines2d.AddBy2Points"
10428: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
10429: stepName = "profile3.Relations2d.AddKeypoint"
10430: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10431: stepName = "profile3.Relations2d.AddKeypoint"
10432: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10433: stepName = "profile3.Relations2d.AddKeypoint"
10434: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10435: stepName = "profile3.Relations2d.AddKeypoint"
10436: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10437: stepName = "profile3.Relations2d.AddFix"
10438: profile3.Relations2d.AddFix(line4)
10439: stepName = "profile3.Relations2d.AddFix"
10440: profile3.Relations2d.AddFix(line6)
10441: stepName = "profile3.Dimensions.Constraint"
10442: profile3.Dimensions.Constraint = False
10443: stepName = "profile3.Dimensions.AddLength"
10444: dimension8 = profile3.Dimensions.AddLength(line4)
10445: stepName = "profile3.Dimensions.AddLength"
10446: dimension9 = profile3.Dimensions.AddLength(line5)
10447: stepName = "profile3.End"
10448: validation10 = profile3.[End](12)
10449: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10450: stepName = "profile3.Visible"
10451: profile3.Visible = False
10452: stepName = "helpers.BodyVolume"
10453: volume11 = BodyVolume(doc)
10454: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10455: array196 = TypedArray("Profile", New Object() {profile3})
10456: model = doc.Models.AddFiniteExtrudedProtrusion(1, array196, PlaneSide(plane1, 2, 2), 0.01)
10457: stepName = "helpers.CheckFeature"
10458: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10459: stepName = "model.ExtrudedProtrusions.Item"
10460: feature12 = model.ExtrudedProtrusions.Item(1)
10461: stepName = "helpers.BasePlane"
10462: plane13 = BasePlane(doc, "XY")
10463: stepName = "doc.ProfileSets.Add"
10464: ps14 = doc.ProfileSets.Add()
10465: stepName = "ps14.Profiles.Add"
10466: profile15 = ps14.Profiles.Add(plane13)
10467: stepName = "profile15.Circles2d.AddByCenterRadius"
10468: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
10469: stepName = "profile15.Relations2d.AddFix"
10470: profile15.Relations2d.AddFix(circle16)
10471: stepName = "profile15.Dimensions.Constraint"
10472: profile15.Dimensions.Constraint = False
10473: stepName = "profile15.Dimensions.AddCircularDiameter"
10474: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
10475: stepName = "profile15.End"
10476: validation18 = profile15.[End](12)
10477: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
10478: stepName = "profile15.Visible"
10479: profile15.Visible = False
10480: stepName = "helpers.NewBody"
10481: NewBody(doc, "Body3")
10482: stepName = "helpers.BodyVolume"
10483: volume19 = BodyVolume(doc)
10484: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10485: array197 = TypedArray("Profile", New Object() {profile15})
10486: model = doc.Models.AddFiniteExtrudedProtrusion(1, array197, PlaneSide(plane13, 2, 2), 0.015)
10487: stepName = "helpers.CheckFeature"
10488: CheckFeature(doc, model, volume19, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
            Case "E02b"
10490: stepName = "helpers.BasePlane"
10491: plane1 = BasePlane(doc, "XY")
10492: stepName = "doc.ProfileSets.Add"
10493: ps2 = doc.ProfileSets.Add()
10494: stepName = "ps2.Profiles.Add"
10495: profile3 = ps2.Profiles.Add(plane1)
10496: stepName = "profile3.Lines2d.AddBy2Points"
10497: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
10498: stepName = "profile3.Lines2d.AddBy2Points"
10499: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
10500: stepName = "profile3.Lines2d.AddBy2Points"
10501: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
10502: stepName = "profile3.Lines2d.AddBy2Points"
10503: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
10504: stepName = "profile3.Relations2d.AddKeypoint"
10505: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10506: stepName = "profile3.Relations2d.AddKeypoint"
10507: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10508: stepName = "profile3.Relations2d.AddKeypoint"
10509: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10510: stepName = "profile3.Relations2d.AddKeypoint"
10511: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10512: stepName = "profile3.Relations2d.AddFix"
10513: profile3.Relations2d.AddFix(line4)
10514: stepName = "profile3.Relations2d.AddFix"
10515: profile3.Relations2d.AddFix(line6)
10516: stepName = "profile3.Dimensions.Constraint"
10517: profile3.Dimensions.Constraint = False
10518: stepName = "profile3.Dimensions.AddLength"
10519: dimension8 = profile3.Dimensions.AddLength(line4)
10520: stepName = "profile3.Dimensions.AddLength"
10521: dimension9 = profile3.Dimensions.AddLength(line5)
10522: stepName = "profile3.End"
10523: validation10 = profile3.[End](12)
10524: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10525: stepName = "profile3.Visible"
10526: profile3.Visible = False
10527: stepName = "helpers.BodyVolume"
10528: volume11 = BodyVolume(doc)
10529: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10530: array198 = TypedArray("Profile", New Object() {profile3})
10531: model = doc.Models.AddFiniteExtrudedProtrusion(1, array198, PlaneSide(plane1, 2, 2), 0.01)
10532: stepName = "helpers.CheckFeature"
10533: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10534: stepName = "model.ExtrudedProtrusions.Item"
10535: feature12 = model.ExtrudedProtrusions.Item(1)
10536: stepName = "helpers.BasePlane"
10537: plane13 = BasePlane(doc, "XY")
10538: stepName = "doc.ProfileSets.Add"
10539: ps14 = doc.ProfileSets.Add()
10540: stepName = "ps14.Profiles.Add"
10541: profile15 = ps14.Profiles.Add(plane13)
10542: stepName = "profile15.Circles2d.AddByCenterRadius"
10543: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
10544: stepName = "profile15.Relations2d.AddFix"
10545: profile15.Relations2d.AddFix(circle16)
10546: stepName = "profile15.Dimensions.Constraint"
10547: profile15.Dimensions.Constraint = False
10548: stepName = "profile15.Dimensions.AddCircularDiameter"
10549: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
10550: stepName = "profile15.End"
10551: validation18 = profile15.[End](12)
10552: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
10553: stepName = "profile15.Visible"
10554: profile15.Visible = False
10555: stepName = "helpers.BodyVolume"
10556: volume20 = BodyVolume(doc)
10557: stepName = "model.ExtrudedProtrusions.AddFinite"
10558: feature19 = model.ExtrudedProtrusions.AddFinite(profile15, 1, PlaneSide(plane13, 2, 2), 0.015)
10559: stepName = "helpers.CheckFeature"
10560: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "E02c"
10562: stepName = "helpers.BasePlane"
10563: plane1 = BasePlane(doc, "XY")
10564: stepName = "doc.ProfileSets.Add"
10565: ps2 = doc.ProfileSets.Add()
10566: stepName = "ps2.Profiles.Add"
10567: profile3 = ps2.Profiles.Add(plane1)
10568: stepName = "profile3.Lines2d.AddBy2Points"
10569: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
10570: stepName = "profile3.Lines2d.AddBy2Points"
10571: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
10572: stepName = "profile3.Lines2d.AddBy2Points"
10573: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
10574: stepName = "profile3.Lines2d.AddBy2Points"
10575: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
10576: stepName = "profile3.Relations2d.AddKeypoint"
10577: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10578: stepName = "profile3.Relations2d.AddKeypoint"
10579: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10580: stepName = "profile3.Relations2d.AddKeypoint"
10581: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10582: stepName = "profile3.Relations2d.AddKeypoint"
10583: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10584: stepName = "profile3.Relations2d.AddFix"
10585: profile3.Relations2d.AddFix(line4)
10586: stepName = "profile3.Relations2d.AddFix"
10587: profile3.Relations2d.AddFix(line6)
10588: stepName = "profile3.Dimensions.Constraint"
10589: profile3.Dimensions.Constraint = False
10590: stepName = "profile3.Dimensions.AddLength"
10591: dimension8 = profile3.Dimensions.AddLength(line4)
10592: stepName = "profile3.Dimensions.AddLength"
10593: dimension9 = profile3.Dimensions.AddLength(line5)
10594: stepName = "profile3.End"
10595: validation10 = profile3.[End](12)
10596: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10597: stepName = "profile3.Visible"
10598: profile3.Visible = False
10599: stepName = "helpers.BodyVolume"
10600: volume11 = BodyVolume(doc)
10601: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10602: array199 = TypedArray("Profile", New Object() {profile3})
10603: model = doc.Models.AddFiniteExtrudedProtrusion(1, array199, PlaneSide(plane1, 2, 2), 0.01)
10604: stepName = "helpers.CheckFeature"
10605: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10606: stepName = "model.ExtrudedProtrusions.Item"
10607: feature12 = model.ExtrudedProtrusions.Item(1)
10608: stepName = "helpers.BasePlane"
10609: plane13 = BasePlane(doc, "XY")
10610: stepName = "doc.ProfileSets.Add"
10611: ps14 = doc.ProfileSets.Add()
10612: stepName = "ps14.Profiles.Add"
10613: profile15 = ps14.Profiles.Add(plane13)
10614: stepName = "profile15.Circles2d.AddByCenterRadius"
10615: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
10616: stepName = "profile15.Relations2d.AddFix"
10617: profile15.Relations2d.AddFix(circle16)
10618: stepName = "profile15.Dimensions.Constraint"
10619: profile15.Dimensions.Constraint = False
10620: stepName = "profile15.Dimensions.AddCircularDiameter"
10621: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
10622: stepName = "profile15.End"
10623: validation18 = profile15.[End](12)
10624: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
10625: stepName = "profile15.Visible"
10626: profile15.Visible = False
10627: stepName = "helpers.BodyVolume"
10628: volume20 = BodyVolume(doc)
10629: stepName = "model.ExtrudedCutouts.AddFinite"
10630: feature19 = model.ExtrudedCutouts.AddFinite(profile15, 1, PlaneSide(plane13, 2, 2), 0.015)
10631: stepName = "helpers.CheckFeature"
10632: CheckFeature(doc, feature19, volume20, "change", "model.ExtrudedCutouts.AddFinite", False)
            Case "E02d"
10634: stepName = "helpers.BasePlane"
10635: plane1 = BasePlane(doc, "XY")
10636: stepName = "doc.ProfileSets.Add"
10637: ps2 = doc.ProfileSets.Add()
10638: stepName = "ps2.Profiles.Add"
10639: profile3 = ps2.Profiles.Add(plane1)
10640: stepName = "profile3.Lines2d.AddBy2Points"
10641: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
10642: stepName = "profile3.Lines2d.AddBy2Points"
10643: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
10644: stepName = "profile3.Lines2d.AddBy2Points"
10645: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
10646: stepName = "profile3.Lines2d.AddBy2Points"
10647: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
10648: stepName = "profile3.Relations2d.AddKeypoint"
10649: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10650: stepName = "profile3.Relations2d.AddKeypoint"
10651: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10652: stepName = "profile3.Relations2d.AddKeypoint"
10653: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10654: stepName = "profile3.Relations2d.AddKeypoint"
10655: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10656: stepName = "profile3.Relations2d.AddFix"
10657: profile3.Relations2d.AddFix(line4)
10658: stepName = "profile3.Relations2d.AddFix"
10659: profile3.Relations2d.AddFix(line6)
10660: stepName = "profile3.Dimensions.Constraint"
10661: profile3.Dimensions.Constraint = False
10662: stepName = "profile3.Dimensions.AddLength"
10663: dimension8 = profile3.Dimensions.AddLength(line4)
10664: stepName = "profile3.Dimensions.AddLength"
10665: dimension9 = profile3.Dimensions.AddLength(line5)
10666: stepName = "profile3.End"
10667: validation10 = profile3.[End](12)
10668: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10669: stepName = "profile3.Visible"
10670: profile3.Visible = False
10671: stepName = "helpers.BodyVolume"
10672: volume11 = BodyVolume(doc)
10673: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10674: array200 = TypedArray("Profile", New Object() {profile3})
10675: model = doc.Models.AddFiniteExtrudedProtrusion(1, array200, PlaneSide(plane1, 2, 2), 0.01)
10676: stepName = "helpers.CheckFeature"
10677: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10678: stepName = "model.ExtrudedProtrusions.Item"
10679: feature12 = model.ExtrudedProtrusions.Item(1)
10680: stepName = "helpers.BasePlane"
10681: plane13 = BasePlane(doc, "XY")
10682: stepName = "doc.ProfileSets.Add"
10683: ps14 = doc.ProfileSets.Add()
10684: stepName = "ps14.Profiles.Add"
10685: profile15 = ps14.Profiles.Add(plane13)
10686: stepName = "profile15.Circles2d.AddByCenterRadius"
10687: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
10688: stepName = "profile15.Relations2d.AddFix"
10689: profile15.Relations2d.AddFix(circle16)
10690: stepName = "profile15.Dimensions.Constraint"
10691: profile15.Dimensions.Constraint = False
10692: stepName = "profile15.Dimensions.AddCircularDiameter"
10693: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
10694: stepName = "profile15.End"
10695: validation18 = profile15.[End](12)
10696: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
10697: stepName = "profile15.Visible"
10698: profile15.Visible = False
10699: stepName = "helpers.NewBody"
10700: NewBody(doc, "Body3")
10701: stepName = "helpers.BodyVolume"
10702: volume19 = BodyVolume(doc)
10703: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10704: array201 = TypedArray("Profile", New Object() {profile15})
10705: model = doc.Models.AddFiniteExtrudedProtrusion(1, array201, PlaneSide(plane13, 2, 2), 0.015)
10706: stepName = "helpers.CheckFeature"
10707: CheckFeature(doc, model, volume19, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10708: stepName = "helpers.BodyVolume"
10709: volume20 = BodyVolume(doc)
10710: stepName = "helpers.IntersectBodies"
10711: IntersectBodies(doc, 1, 2)
10712: stepName = "helpers.CheckFeature"
10713: CheckFeature(doc, model, volume20, "change", "intersect", True)
            Case "E02e"
10715: stepName = "helpers.BasePlane"
10716: plane1 = BasePlane(doc, "XY")
10717: stepName = "doc.ProfileSets.Add"
10718: ps2 = doc.ProfileSets.Add()
10719: stepName = "ps2.Profiles.Add"
10720: profile3 = ps2.Profiles.Add(plane1)
10721: stepName = "profile3.Lines2d.AddBy2Points"
10722: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
10723: stepName = "profile3.Lines2d.AddBy2Points"
10724: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
10725: stepName = "profile3.Lines2d.AddBy2Points"
10726: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
10727: stepName = "profile3.Lines2d.AddBy2Points"
10728: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
10729: stepName = "profile3.Relations2d.AddKeypoint"
10730: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10731: stepName = "profile3.Relations2d.AddKeypoint"
10732: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10733: stepName = "profile3.Relations2d.AddKeypoint"
10734: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10735: stepName = "profile3.Relations2d.AddKeypoint"
10736: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10737: stepName = "profile3.Relations2d.AddFix"
10738: profile3.Relations2d.AddFix(line4)
10739: stepName = "profile3.Relations2d.AddFix"
10740: profile3.Relations2d.AddFix(line6)
10741: stepName = "profile3.Dimensions.Constraint"
10742: profile3.Dimensions.Constraint = False
10743: stepName = "profile3.Dimensions.AddLength"
10744: dimension8 = profile3.Dimensions.AddLength(line4)
10745: stepName = "profile3.Dimensions.AddLength"
10746: dimension9 = profile3.Dimensions.AddLength(line5)
10747: stepName = "profile3.End"
10748: validation10 = profile3.[End](12)
10749: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10750: stepName = "profile3.Visible"
10751: profile3.Visible = False
10752: stepName = "helpers.BodyVolume"
10753: volume11 = BodyVolume(doc)
10754: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10755: array202 = TypedArray("Profile", New Object() {profile3})
10756: model = doc.Models.AddFiniteExtrudedProtrusion(1, array202, PlaneSide(plane1, 2, 2), 0.01)
10757: stepName = "helpers.CheckFeature"
10758: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10759: stepName = "model.ExtrudedProtrusions.Item"
10760: feature12 = model.ExtrudedProtrusions.Item(1)
10761: stepName = "helpers.BasePlane"
10762: plane13 = BasePlane(doc, "XY")
10763: stepName = "doc.ProfileSets.Add"
10764: ps14 = doc.ProfileSets.Add()
10765: stepName = "ps14.Profiles.Add"
10766: profile15 = ps14.Profiles.Add(plane13)
10767: stepName = "profile15.Circles2d.AddByCenterRadius"
10768: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
10769: stepName = "profile15.Relations2d.AddFix"
10770: profile15.Relations2d.AddFix(circle16)
10771: stepName = "profile15.Dimensions.Constraint"
10772: profile15.Dimensions.Constraint = False
10773: stepName = "profile15.Dimensions.AddCircularDiameter"
10774: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
10775: stepName = "profile15.End"
10776: validation18 = profile15.[End](12)
10777: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
10778: stepName = "profile15.Visible"
10779: profile15.Visible = False
10780: stepName = "helpers.BodyVolume"
10781: volume20 = BodyVolume(doc)
10782: stepName = "model.ExtrudedCutouts.AddThroughAll"
10783: feature19 = model.ExtrudedCutouts.AddThroughAll(profile15, 1, PlaneSide(plane13, 2, 2))
10784: stepName = "helpers.CheckFeature"
10785: CheckFeature(doc, feature19, volume20, "change", "model.ExtrudedCutouts.AddThroughAll", False)
            Case "E03a"
10787: stepName = "helpers.BasePlane"
10788: plane1 = BasePlane(doc, "XY")
10789: stepName = "doc.ProfileSets.Add"
10790: ps2 = doc.ProfileSets.Add()
10791: stepName = "ps2.Profiles.Add"
10792: profile3 = ps2.Profiles.Add(plane1)
10793: stepName = "profile3.Lines2d.AddBy2Points"
10794: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10795: stepName = "profile3.Lines2d.AddBy2Points"
10796: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10797: stepName = "profile3.Lines2d.AddBy2Points"
10798: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10799: stepName = "profile3.Lines2d.AddBy2Points"
10800: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10801: stepName = "profile3.Relations2d.AddKeypoint"
10802: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10803: stepName = "profile3.Relations2d.AddKeypoint"
10804: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10805: stepName = "profile3.Relations2d.AddKeypoint"
10806: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10807: stepName = "profile3.Relations2d.AddKeypoint"
10808: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10809: stepName = "profile3.Relations2d.AddFix"
10810: profile3.Relations2d.AddFix(line4)
10811: stepName = "profile3.Relations2d.AddFix"
10812: profile3.Relations2d.AddFix(line6)
10813: stepName = "profile3.Dimensions.Constraint"
10814: profile3.Dimensions.Constraint = False
10815: stepName = "profile3.Dimensions.AddLength"
10816: dimension8 = profile3.Dimensions.AddLength(line4)
10817: stepName = "profile3.Dimensions.AddLength"
10818: dimension9 = profile3.Dimensions.AddLength(line5)
10819: stepName = "profile3.End"
10820: validation10 = profile3.[End](12)
10821: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10822: stepName = "profile3.Visible"
10823: profile3.Visible = False
10824: stepName = "helpers.BodyVolume"
10825: volume11 = BodyVolume(doc)
10826: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10827: array203 = TypedArray("Profile", New Object() {profile3})
10828: model = doc.Models.AddFiniteExtrudedProtrusion(1, array203, PlaneSide(plane1, 2, 2), 0.01)
10829: stepName = "helpers.CheckFeature"
10830: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10831: stepName = "model.ExtrudedProtrusions.Item"
10832: feature12 = model.ExtrudedProtrusions.Item(1)
10833: stepName = "helpers.BasePlane"
10834: plane13 = BasePlane(doc, "YZ")
10835: stepName = "doc.RefPlanes.AddParallelByDistance"
10836: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
10837: stepName = "helpers.BasePlane"
10838: plane15 = BasePlane(doc, "YZ")
10839: stepName = "doc.RefPlanes.AddParallelByDistance"
10840: plane16 = doc.RefPlanes.AddParallelByDistance(plane15, 0.03, PlaneSide(plane15, 0, 2))
10841: stepName = "helpers.SplitBody"
10842: SplitBody(doc, model, plane16)
            Case "E03b"
10844: stepName = "helpers.BasePlane"
10845: plane1 = BasePlane(doc, "XY")
10846: stepName = "doc.ProfileSets.Add"
10847: ps2 = doc.ProfileSets.Add()
10848: stepName = "ps2.Profiles.Add"
10849: profile3 = ps2.Profiles.Add(plane1)
10850: stepName = "profile3.Lines2d.AddBy2Points"
10851: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10852: stepName = "profile3.Lines2d.AddBy2Points"
10853: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10854: stepName = "profile3.Lines2d.AddBy2Points"
10855: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10856: stepName = "profile3.Lines2d.AddBy2Points"
10857: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10858: stepName = "profile3.Relations2d.AddKeypoint"
10859: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10860: stepName = "profile3.Relations2d.AddKeypoint"
10861: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10862: stepName = "profile3.Relations2d.AddKeypoint"
10863: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10864: stepName = "profile3.Relations2d.AddKeypoint"
10865: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10866: stepName = "profile3.Relations2d.AddFix"
10867: profile3.Relations2d.AddFix(line4)
10868: stepName = "profile3.Relations2d.AddFix"
10869: profile3.Relations2d.AddFix(line6)
10870: stepName = "profile3.Dimensions.Constraint"
10871: profile3.Dimensions.Constraint = False
10872: stepName = "profile3.Dimensions.AddLength"
10873: dimension8 = profile3.Dimensions.AddLength(line4)
10874: stepName = "profile3.Dimensions.AddLength"
10875: dimension9 = profile3.Dimensions.AddLength(line5)
10876: stepName = "profile3.End"
10877: validation10 = profile3.[End](12)
10878: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10879: stepName = "profile3.Visible"
10880: profile3.Visible = False
10881: stepName = "helpers.BodyVolume"
10882: volume11 = BodyVolume(doc)
10883: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10884: array204 = TypedArray("Profile", New Object() {profile3})
10885: model = doc.Models.AddFiniteExtrudedProtrusion(1, array204, PlaneSide(plane1, 2, 2), 0.01)
10886: stepName = "helpers.CheckFeature"
10887: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10888: stepName = "model.ExtrudedProtrusions.Item"
10889: feature12 = model.ExtrudedProtrusions.Item(1)
10890: stepName = "helpers.BasePlane"
10891: plane13 = BasePlane(doc, "YZ")
10892: stepName = "doc.RefPlanes.AddParallelByDistance"
10893: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
10894: stepName = "helpers.BodyVolume"
10895: volume15 = BodyVolume(doc)
10896: stepName = "helpers.BasePlane"
10897: plane16 = BasePlane(doc, "YZ")
10898: stepName = "doc.RefPlanes.AddParallelByDistance"
10899: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 0, 2))
10900: stepName = "helpers.TrimBody"
10901: TrimBody(model, plane17, 5)
10902: stepName = "helpers.CheckFeature"
10903: CheckFeature(doc, model, volume15, "change", "trim", True)
            Case "E03c"
10905: stepName = "helpers.BasePlane"
10906: plane1 = BasePlane(doc, "XY")
10907: stepName = "doc.ProfileSets.Add"
10908: ps2 = doc.ProfileSets.Add()
10909: stepName = "ps2.Profiles.Add"
10910: profile3 = ps2.Profiles.Add(plane1)
10911: stepName = "profile3.Lines2d.AddBy2Points"
10912: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10913: stepName = "profile3.Lines2d.AddBy2Points"
10914: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10915: stepName = "profile3.Lines2d.AddBy2Points"
10916: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10917: stepName = "profile3.Lines2d.AddBy2Points"
10918: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10919: stepName = "profile3.Relations2d.AddKeypoint"
10920: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10921: stepName = "profile3.Relations2d.AddKeypoint"
10922: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10923: stepName = "profile3.Relations2d.AddKeypoint"
10924: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10925: stepName = "profile3.Relations2d.AddKeypoint"
10926: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10927: stepName = "profile3.Relations2d.AddFix"
10928: profile3.Relations2d.AddFix(line4)
10929: stepName = "profile3.Relations2d.AddFix"
10930: profile3.Relations2d.AddFix(line6)
10931: stepName = "profile3.Dimensions.Constraint"
10932: profile3.Dimensions.Constraint = False
10933: stepName = "profile3.Dimensions.AddLength"
10934: dimension8 = profile3.Dimensions.AddLength(line4)
10935: stepName = "profile3.Dimensions.AddLength"
10936: dimension9 = profile3.Dimensions.AddLength(line5)
10937: stepName = "profile3.End"
10938: validation10 = profile3.[End](12)
10939: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10940: stepName = "profile3.Visible"
10941: profile3.Visible = False
10942: stepName = "helpers.BodyVolume"
10943: volume11 = BodyVolume(doc)
10944: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10945: array205 = TypedArray("Profile", New Object() {profile3})
10946: model = doc.Models.AddFiniteExtrudedProtrusion(1, array205, PlaneSide(plane1, 2, 2), 0.01)
10947: stepName = "helpers.CheckFeature"
10948: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10949: stepName = "model.ExtrudedProtrusions.Item"
10950: feature12 = model.ExtrudedProtrusions.Item(1)
10951: stepName = "helpers.BasePlane"
10952: plane13 = BasePlane(doc, "YZ")
10953: stepName = "doc.RefPlanes.AddParallelByDistance"
10954: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
10955: stepName = "helpers.BodyVolume"
10956: volume15 = BodyVolume(doc)
10957: stepName = "helpers.BasePlane"
10958: plane16 = BasePlane(doc, "YZ")
10959: stepName = "doc.RefPlanes.AddParallelByDistance"
10960: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 0, 2))
10961: stepName = "helpers.TrimBody"
10962: TrimBody(model, plane17, 4)
10963: stepName = "helpers.CheckFeature"
10964: CheckFeature(doc, model, volume15, "change", "trim", True)
            Case "E03d"
10966: stepName = "helpers.BasePlane"
10967: plane1 = BasePlane(doc, "XY")
10968: stepName = "doc.ProfileSets.Add"
10969: ps2 = doc.ProfileSets.Add()
10970: stepName = "ps2.Profiles.Add"
10971: profile3 = ps2.Profiles.Add(plane1)
10972: stepName = "profile3.Lines2d.AddBy2Points"
10973: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10974: stepName = "profile3.Lines2d.AddBy2Points"
10975: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10976: stepName = "profile3.Lines2d.AddBy2Points"
10977: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10978: stepName = "profile3.Lines2d.AddBy2Points"
10979: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10980: stepName = "profile3.Relations2d.AddKeypoint"
10981: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10982: stepName = "profile3.Relations2d.AddKeypoint"
10983: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10984: stepName = "profile3.Relations2d.AddKeypoint"
10985: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10986: stepName = "profile3.Relations2d.AddKeypoint"
10987: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10988: stepName = "profile3.Relations2d.AddFix"
10989: profile3.Relations2d.AddFix(line4)
10990: stepName = "profile3.Relations2d.AddFix"
10991: profile3.Relations2d.AddFix(line6)
10992: stepName = "profile3.Dimensions.Constraint"
10993: profile3.Dimensions.Constraint = False
10994: stepName = "profile3.Dimensions.AddLength"
10995: dimension8 = profile3.Dimensions.AddLength(line4)
10996: stepName = "profile3.Dimensions.AddLength"
10997: dimension9 = profile3.Dimensions.AddLength(line5)
10998: stepName = "profile3.End"
10999: validation10 = profile3.[End](12)
11000: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11001: stepName = "profile3.Visible"
11002: profile3.Visible = False
11003: stepName = "helpers.BodyVolume"
11004: volume11 = BodyVolume(doc)
11005: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11006: array206 = TypedArray("Profile", New Object() {profile3})
11007: model = doc.Models.AddFiniteExtrudedProtrusion(1, array206, PlaneSide(plane1, 2, 2), 0.01)
11008: stepName = "helpers.CheckFeature"
11009: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11010: stepName = "model.ExtrudedProtrusions.Item"
11011: feature12 = model.ExtrudedProtrusions.Item(1)
11012: stepName = "helpers.BasePlane"
11013: plane13 = BasePlane(doc, "YZ")
11014: stepName = "doc.RefPlanes.AddParallelByDistance"
11015: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
11016: stepName = "helpers.FaceAt"
11017: face15 = FaceAt(model, 0.05, 0.03, 0.01, 0, 0, 1)
11018: stepName = "helpers.BasePlane"
11019: plane16 = BasePlane(doc, "YZ")
11020: stepName = "doc.RefPlanes.AddParallelByDistance"
11021: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 0, 2))
11022: stepName = "helpers.SplitFaceBy"
11023: SplitFaceBy(model, face15, plane17)
            Case "D01a"
            Case "D01b"
            Case "D01c"
            Case "D01d"
            Case "D01e"
            Case "D01f"
            Case "D01h"
            Case "D02a"
            Case "D03a"
            Case "D04a"
11034: stepName = "helpers.BasePlane"
11035: plane1 = BasePlane(doc, "XZ")
11036: stepName = "doc.ProfileSets.Add"
11037: ps2 = doc.ProfileSets.Add()
11038: stepName = "ps2.Profiles.Add"
11039: profile3 = ps2.Profiles.Add(plane1)
11040: stepName = "profile3.Lines2d.AddBy2Points"
11041: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.0, 0.0, 0), Coordinate(profile3, 0.04, 0.0, 0.0, 1))
11042: stepName = "profile3.Dimensions.Constraint"
11043: profile3.Dimensions.Constraint = False
11044: stepName = "profile3.Dimensions.AddLength"
11045: dimension5 = profile3.Dimensions.AddLength(line4)
11046: stepName = "profile3.Lines2d.AddBy2Points"
11047: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.0, 0.0, 0), Coordinate(profile3, 0.04, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.0, 0.005, 0), Coordinate(profile3, 0.04, 0.0, 0.005, 1))
11048: stepName = "profile3.Dimensions.Constraint"
11049: profile3.Dimensions.Constraint = False
11050: stepName = "profile3.Dimensions.AddLength"
11051: dimension7 = profile3.Dimensions.AddLength(line6)
11052: stepName = "profile3.Lines2d.AddBy2Points"
11053: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.0, 0.005, 0), Coordinate(profile3, 0.04, 0.0, 0.005, 1), Coordinate(profile3, 0.005, 0.0, 0.005, 0), Coordinate(profile3, 0.005, 0.0, 0.005, 1))
11054: stepName = "profile3.Dimensions.Constraint"
11055: profile3.Dimensions.Constraint = False
11056: stepName = "profile3.Dimensions.AddLength"
11057: dimension9 = profile3.Dimensions.AddLength(line8)
11058: stepName = "profile3.Lines2d.AddBy2Points"
11059: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.0, 0.005, 0), Coordinate(profile3, 0.005, 0.0, 0.005, 1), Coordinate(profile3, 0.005, 0.0, 0.03, 0), Coordinate(profile3, 0.005, 0.0, 0.03, 1))
11060: stepName = "profile3.Dimensions.Constraint"
11061: profile3.Dimensions.Constraint = False
11062: stepName = "profile3.Dimensions.AddLength"
11063: dimension11 = profile3.Dimensions.AddLength(line10)
11064: stepName = "profile3.Lines2d.AddBy2Points"
11065: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.0, 0.03, 0), Coordinate(profile3, 0.005, 0.0, 0.03, 1), Coordinate(profile3, 0.0, 0.0, 0.03, 0), Coordinate(profile3, 0.0, 0.0, 0.03, 1))
11066: stepName = "profile3.Dimensions.Constraint"
11067: profile3.Dimensions.Constraint = False
11068: stepName = "profile3.Dimensions.AddLength"
11069: dimension13 = profile3.Dimensions.AddLength(line12)
11070: stepName = "profile3.Lines2d.AddBy2Points"
11071: line14 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.03, 0), Coordinate(profile3, 0.0, 0.0, 0.03, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11072: stepName = "profile3.Dimensions.Constraint"
11073: profile3.Dimensions.Constraint = False
11074: stepName = "profile3.Dimensions.AddLength"
11075: dimension15 = profile3.Dimensions.AddLength(line14)
11076: stepName = "profile3.Relations2d.AddKeypoint"
11077: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
11078: stepName = "profile3.Relations2d.AddKeypoint"
11079: profile3.Relations2d.AddKeypoint(line6, 1, line8, 0)
11080: stepName = "profile3.Relations2d.AddKeypoint"
11081: profile3.Relations2d.AddKeypoint(line8, 1, line10, 0)
11082: stepName = "profile3.Relations2d.AddKeypoint"
11083: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
11084: stepName = "profile3.Relations2d.AddKeypoint"
11085: profile3.Relations2d.AddKeypoint(line12, 1, line14, 0)
11086: stepName = "profile3.Relations2d.AddFix"
11087: profile3.Relations2d.AddFix(line4)
11088: stepName = "profile3.End"
11089: validation16 = profile3.[End](12)
11090: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
11091: stepName = "profile3.Visible"
11092: profile3.Visible = False
11093: stepName = "helpers.BodyVolume"
11094: volume17 = BodyVolume(doc)
11095: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11096: array207 = TypedArray("Profile", New Object() {profile3})
11097: model = doc.Models.AddFiniteExtrudedProtrusion(1, array207, PlaneSide(plane1, 1, 2), 0.03)
11098: stepName = "helpers.CheckFeature"
11099: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11100: stepName = "model.ExtrudedProtrusions.Item"
11101: feature18 = model.ExtrudedProtrusions.Item(1)
11102: stepName = "helpers.FaceAt"
11103: face19 = FaceAt(model, 0.025, 0.015, 0.005, 0, 0, 1)
11104: stepName = "doc.RefPlanes.AddParallelByDistance"
11105: plane20 = doc.RefPlanes.AddParallelByDistance(face19, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
11106: stepName = "doc.ProfileSets.Add"
11107: ps21 = doc.ProfileSets.Add()
11108: stepName = "ps21.Profiles.Add"
11109: profile22 = ps21.Profiles.Add(plane20)
11110: stepName = "profile22.Holes2d.Add"
11111: point23 = profile22.Holes2d.Add(Coordinate(profile22, 0.025, 0.015, 0.005, 0), Coordinate(profile22, 0.025, 0.015, 0.005, 1))
11112: stepName = "profile22.End"
11113: validation24 = profile22.[End](1)
11114: If CInt(validation24) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation24))
11115: stepName = "profile22.Visible"
11116: profile22.Visible = False
11117: stepName = "doc.HoleDataCollection.Add"
11118: holedata25 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
11119: stepName = "helpers.BodyVolume"
11120: volume27 = BodyVolume(doc)
11121: stepName = "model.Holes.AddThroughAll"
11122: hole26 = model.Holes.AddThroughAll(profile22, 1, holedata25)
11123: stepName = "helpers.CheckFeature"
11124: CheckFeature(doc, hole26, volume27, "change", "model.Holes.AddThroughAll", False)
            Case "D06a"
11126: stepName = "helpers.BasePlane"
11127: plane1 = BasePlane(doc, "XY")
11128: stepName = "doc.ProfileSets.Add"
11129: ps2 = doc.ProfileSets.Add()
11130: stepName = "ps2.Profiles.Add"
11131: profile3 = ps2.Profiles.Add(plane1)
11132: stepName = "profile3.Lines2d.AddBy2Points"
11133: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
11134: stepName = "profile3.Dimensions.Constraint"
11135: profile3.Dimensions.Constraint = False
11136: stepName = "profile3.Dimensions.AddLength"
11137: dimension5 = profile3.Dimensions.AddLength(line4)
11138: stepName = "profile3.Lines2d.AddBy2Points"
11139: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.02, 0.0, 0), Coordinate(profile3, 0.06, 0.02, 0.0, 1))
11140: stepName = "profile3.Dimensions.Constraint"
11141: profile3.Dimensions.Constraint = False
11142: stepName = "profile3.Dimensions.AddLength"
11143: dimension7 = profile3.Dimensions.AddLength(line6)
11144: stepName = "profile3.Lines2d.AddBy2Points"
11145: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.02, 0.0, 0), Coordinate(profile3, 0.06, 0.02, 0.0, 1), Coordinate(profile3, 0.04, 0.04, 0.0, 0), Coordinate(profile3, 0.04, 0.04, 0.0, 1))
11146: stepName = "profile3.Dimensions.Constraint"
11147: profile3.Dimensions.Constraint = False
11148: stepName = "profile3.Dimensions.AddLength"
11149: dimension9 = profile3.Dimensions.AddLength(line8)
11150: stepName = "profile3.Lines2d.AddBy2Points"
11151: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.04, 0.0, 0), Coordinate(profile3, 0.04, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
11152: stepName = "profile3.Dimensions.Constraint"
11153: profile3.Dimensions.Constraint = False
11154: stepName = "profile3.Dimensions.AddLength"
11155: dimension11 = profile3.Dimensions.AddLength(line10)
11156: stepName = "profile3.Lines2d.AddBy2Points"
11157: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11158: stepName = "profile3.Dimensions.Constraint"
11159: profile3.Dimensions.Constraint = False
11160: stepName = "profile3.Dimensions.AddLength"
11161: dimension13 = profile3.Dimensions.AddLength(line12)
11162: stepName = "profile3.Relations2d.AddKeypoint"
11163: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
11164: stepName = "profile3.Relations2d.AddKeypoint"
11165: profile3.Relations2d.AddKeypoint(line6, 1, line8, 0)
11166: stepName = "profile3.Relations2d.AddKeypoint"
11167: profile3.Relations2d.AddKeypoint(line8, 1, line10, 0)
11168: stepName = "profile3.Relations2d.AddKeypoint"
11169: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
11170: stepName = "profile3.Relations2d.AddFix"
11171: profile3.Relations2d.AddFix(line4)
11172: stepName = "profile3.End"
11173: validation14 = profile3.[End](12)
11174: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
11175: stepName = "profile3.Visible"
11176: profile3.Visible = False
11177: stepName = "helpers.BodyVolume"
11178: volume15 = BodyVolume(doc)
11179: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11180: array208 = TypedArray("Profile", New Object() {profile3})
11181: model = doc.Models.AddFiniteExtrudedProtrusion(1, array208, PlaneSide(plane1, 2, 2), 0.01)
11182: stepName = "helpers.CheckFeature"
11183: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11184: stepName = "model.ExtrudedProtrusions.Item"
11185: feature16 = model.ExtrudedProtrusions.Item(1)
11186: stepName = "helpers.FaceAt"
11187: face17 = FaceAt(model, 0.02, 0.02, 0.01, 0, 0, 1)
11188: stepName = "doc.RefPlanes.AddParallelByDistance"
11189: plane18 = doc.RefPlanes.AddParallelByDistance(face17, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
11190: stepName = "doc.ProfileSets.Add"
11191: ps19 = doc.ProfileSets.Add()
11192: stepName = "ps19.Profiles.Add"
11193: profile20 = ps19.Profiles.Add(plane18)
11194: stepName = "profile20.Holes2d.Add"
11195: point21 = profile20.Holes2d.Add(Coordinate(profile20, 0.02, 0.02, 0.01, 0), Coordinate(profile20, 0.02, 0.02, 0.01, 1))
11196: stepName = "profile20.End"
11197: validation22 = profile20.[End](1)
11198: If CInt(validation22) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation22))
11199: stepName = "profile20.Visible"
11200: profile20.Visible = False
11201: stepName = "doc.HoleDataCollection.Add"
11202: holedata23 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.01, 0.0, 0.0, 0.0, 0.0, 0)
11203: stepName = "helpers.BodyVolume"
11204: volume25 = BodyVolume(doc)
11205: stepName = "model.Holes.AddThroughAll"
11206: hole24 = model.Holes.AddThroughAll(profile20, 1, holedata23)
11207: stepName = "helpers.CheckFeature"
11208: CheckFeature(doc, hole24, volume25, "change", "model.Holes.AddThroughAll", False)
            Case "D08a"
            Case "D08b"
            Case "D09a"
            Case "F01a"
11213: stepName = "helpers.BasePlane"
11214: plane1 = BasePlane(doc, "XY")
11215: stepName = "doc.ProfileSets.Add"
11216: ps2 = doc.ProfileSets.Add()
11217: stepName = "ps2.Profiles.Add"
11218: profile3 = ps2.Profiles.Add(plane1)
11219: stepName = "profile3.Lines2d.AddBy2Points"
11220: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11221: stepName = "profile3.Lines2d.AddBy2Points"
11222: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11223: stepName = "profile3.Lines2d.AddBy2Points"
11224: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11225: stepName = "profile3.Lines2d.AddBy2Points"
11226: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11227: stepName = "profile3.Relations2d.AddKeypoint"
11228: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11229: stepName = "profile3.Relations2d.AddKeypoint"
11230: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11231: stepName = "profile3.Relations2d.AddKeypoint"
11232: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11233: stepName = "profile3.Relations2d.AddKeypoint"
11234: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11235: stepName = "profile3.Relations2d.AddFix"
11236: profile3.Relations2d.AddFix(line4)
11237: stepName = "profile3.Relations2d.AddFix"
11238: profile3.Relations2d.AddFix(line6)
11239: stepName = "profile3.Dimensions.Constraint"
11240: profile3.Dimensions.Constraint = False
11241: stepName = "profile3.Dimensions.AddLength"
11242: dimension8 = profile3.Dimensions.AddLength(line4)
11243: stepName = "profile3.Dimensions.AddLength"
11244: dimension9 = profile3.Dimensions.AddLength(line5)
11245: stepName = "profile3.End"
11246: validation10 = profile3.[End](12)
11247: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11248: stepName = "profile3.Visible"
11249: profile3.Visible = False
11250: stepName = "helpers.BodyVolume"
11251: volume11 = BodyVolume(doc)
11252: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11253: array209 = TypedArray("Profile", New Object() {profile3})
11254: model = doc.Models.AddFiniteExtrudedProtrusion(1, array209, PlaneSide(plane1, 2, 2), 0.01)
11255: stepName = "helpers.CheckFeature"
11256: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11257: stepName = "model.ExtrudedProtrusions.Item"
11258: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F04a"
11260: stepName = "helpers.BasePlane"
11261: plane1 = BasePlane(doc, "XY")
11262: stepName = "doc.ProfileSets.Add"
11263: ps2 = doc.ProfileSets.Add()
11264: stepName = "ps2.Profiles.Add"
11265: profile3 = ps2.Profiles.Add(plane1)
11266: stepName = "profile3.Lines2d.AddBy2Points"
11267: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11268: stepName = "profile3.Lines2d.AddBy2Points"
11269: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11270: stepName = "profile3.Lines2d.AddBy2Points"
11271: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11272: stepName = "profile3.Lines2d.AddBy2Points"
11273: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11274: stepName = "profile3.Relations2d.AddKeypoint"
11275: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11276: stepName = "profile3.Relations2d.AddKeypoint"
11277: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11278: stepName = "profile3.Relations2d.AddKeypoint"
11279: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11280: stepName = "profile3.Relations2d.AddKeypoint"
11281: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11282: stepName = "profile3.Relations2d.AddFix"
11283: profile3.Relations2d.AddFix(line4)
11284: stepName = "profile3.Relations2d.AddFix"
11285: profile3.Relations2d.AddFix(line6)
11286: stepName = "profile3.Dimensions.Constraint"
11287: profile3.Dimensions.Constraint = False
11288: stepName = "profile3.Dimensions.AddLength"
11289: dimension8 = profile3.Dimensions.AddLength(line4)
11290: stepName = "profile3.Dimensions.AddLength"
11291: dimension9 = profile3.Dimensions.AddLength(line5)
11292: stepName = "profile3.End"
11293: validation10 = profile3.[End](12)
11294: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11295: stepName = "profile3.Visible"
11296: profile3.Visible = False
11297: stepName = "helpers.BodyVolume"
11298: volume11 = BodyVolume(doc)
11299: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11300: array210 = TypedArray("Profile", New Object() {profile3})
11301: model = doc.Models.AddFiniteExtrudedProtrusion(1, array210, PlaneSide(plane1, 2, 2), 0.01)
11302: stepName = "helpers.CheckFeature"
11303: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11304: stepName = "model.ExtrudedProtrusions.Item"
11305: feature12 = model.ExtrudedProtrusions.Item(1)
11306: stepName = "helpers.FaceAt"
11307: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
11308: stepName = "doc.RefPlanes.AddParallelByDistance"
11309: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
11310: stepName = "doc.ProfileSets.Add"
11311: ps15 = doc.ProfileSets.Add()
11312: stepName = "ps15.Profiles.Add"
11313: profile16 = ps15.Profiles.Add(plane14)
11314: stepName = "profile16.Holes2d.Add"
11315: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
11316: stepName = "profile16.End"
11317: validation18 = profile16.[End](1)
11318: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
11319: stepName = "profile16.Visible"
11320: profile16.Visible = False
11321: stepName = "doc.HoleDataCollection.Add"
11322: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
11323: stepName = "helpers.BodyVolume"
11324: volume21 = BodyVolume(doc)
11325: stepName = "model.Holes.AddThroughAll"
11326: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
11327: stepName = "helpers.CheckFeature"
11328: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "F10a-block"
11330: stepName = "helpers.BasePlane"
11331: plane1 = BasePlane(doc, "XY")
11332: stepName = "doc.ProfileSets.Add"
11333: ps2 = doc.ProfileSets.Add()
11334: stepName = "ps2.Profiles.Add"
11335: profile3 = ps2.Profiles.Add(plane1)
11336: stepName = "profile3.Lines2d.AddBy2Points"
11337: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11338: stepName = "profile3.Lines2d.AddBy2Points"
11339: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11340: stepName = "profile3.Lines2d.AddBy2Points"
11341: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11342: stepName = "profile3.Lines2d.AddBy2Points"
11343: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11344: stepName = "profile3.Relations2d.AddKeypoint"
11345: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11346: stepName = "profile3.Relations2d.AddKeypoint"
11347: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11348: stepName = "profile3.Relations2d.AddKeypoint"
11349: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11350: stepName = "profile3.Relations2d.AddKeypoint"
11351: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11352: stepName = "profile3.Relations2d.AddFix"
11353: profile3.Relations2d.AddFix(line4)
11354: stepName = "profile3.Relations2d.AddFix"
11355: profile3.Relations2d.AddFix(line6)
11356: stepName = "profile3.Dimensions.Constraint"
11357: profile3.Dimensions.Constraint = False
11358: stepName = "profile3.Dimensions.AddLength"
11359: dimension8 = profile3.Dimensions.AddLength(line4)
11360: stepName = "profile3.Dimensions.AddLength"
11361: dimension9 = profile3.Dimensions.AddLength(line5)
11362: stepName = "profile3.End"
11363: validation10 = profile3.[End](12)
11364: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11365: stepName = "profile3.Visible"
11366: profile3.Visible = False
11367: stepName = "helpers.BodyVolume"
11368: volume11 = BodyVolume(doc)
11369: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11370: array211 = TypedArray("Profile", New Object() {profile3})
11371: model = doc.Models.AddFiniteExtrudedProtrusion(1, array211, PlaneSide(plane1, 2, 2), 0.01)
11372: stepName = "helpers.CheckFeature"
11373: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11374: stepName = "model.ExtrudedProtrusions.Item"
11375: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10a-pin"
11377: stepName = "helpers.BasePlane"
11378: plane1 = BasePlane(doc, "XY")
11379: stepName = "doc.ProfileSets.Add"
11380: ps2 = doc.ProfileSets.Add()
11381: stepName = "ps2.Profiles.Add"
11382: profile3 = ps2.Profiles.Add(plane1)
11383: stepName = "profile3.Circles2d.AddByCenterRadius"
11384: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
11385: stepName = "profile3.Relations2d.AddFix"
11386: profile3.Relations2d.AddFix(circle4)
11387: stepName = "profile3.Dimensions.Constraint"
11388: profile3.Dimensions.Constraint = False
11389: stepName = "profile3.Dimensions.AddCircularDiameter"
11390: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
11391: stepName = "profile3.End"
11392: validation6 = profile3.[End](12)
11393: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
11394: stepName = "profile3.Visible"
11395: profile3.Visible = False
11396: stepName = "helpers.BodyVolume"
11397: volume7 = BodyVolume(doc)
11398: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11399: array212 = TypedArray("Profile", New Object() {profile3})
11400: model = doc.Models.AddFiniteExtrudedProtrusion(1, array212, PlaneSide(plane1, 2, 2), 0.02)
11401: stepName = "helpers.CheckFeature"
11402: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11403: stepName = "model.ExtrudedProtrusions.Item"
11404: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "D09a-D09-part"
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
11446: array213 = TypedArray("Profile", New Object() {profile3})
11447: model = doc.Models.AddFiniteExtrudedProtrusion(1, array213, PlaneSide(plane1, 2, 2), 0.01)
11448: stepName = "helpers.CheckFeature"
11449: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11450: stepName = "model.ExtrudedProtrusions.Item"
11451: feature12 = model.ExtrudedProtrusions.Item(1)
            Case Else
11453: Throw New Exception("No emitted design: " & id)
        End Select
        Catch ex As Exception
11456: If flangeDiagnosticText <> "" Then LogMessage(id & ": " & flangeDiagnosticText)
11457: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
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
11468: Return ConvertLibrary(DirectCast(library, System.Runtime.InteropServices.ComTypes.ITypeLib))
    End Function
    Public Shared Function ConvertLibrary(ByVal library As System.Runtime.InteropServices.ComTypes.ITypeLib) As System.Reflection.Assembly
11471: Dim name As String = System.Runtime.InteropServices.Marshal.GetTypeLibName(library)
11472: If Cache.ContainsKey(name) Then Return Cache(name)
11473: Dim converter As New System.Runtime.InteropServices.TypeLibConverter()
11474: Dim result As System.Reflection.Assembly = converter.ConvertTypeLibToAssembly(library, "Interop." & name & ".dll", System.Runtime.InteropServices.TypeLibImporterFlags.None, New InteropSink(), Nothing, Nothing, "Interop." & name, Nothing)
        Cache.Add(name, result)
11476: Return result
    End Function
End Class

'@
Add-Type -TypeDefinition $source -Language VisualBasic -ReferencedAssemblies 'System.dll','System.Core.dll','Microsoft.VisualBasic.dll','System.Web.Extensions.dll'
$designs = @'
[{"id":"P01a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P01b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":7200,"bbox":[[-10,-15,0],[10,15,12]]}},{"id":"P02a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":62831.85,"bbox":[[-30,-30,0],[30,30,40]]}},{"id":"P02b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":47123.89,"bbox":[[null,null,0],[null,null,40]],"hints":[{"bbox":[[null,null,-40],[null,null,0]],"text":"It sits below the XY plane (upside down). Fig. 2 shows how to keep it above."}]}},{"id":"P03a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5803.65,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P03b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5671.7,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P04a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5991.42,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P04b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5980.69,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P04c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5982.83,"bbox":[[-10,-15,0],[10,15,10]],"hints":[{"volume":5961.36,"text":"Both edges look like R3, so it was probably made from P04b. Open P04a (R2), add the second edge to the same fillet, and Save As P04c."}]}},{"id":"P04d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":null,"bbox":[[-10,-15,0],[10,15,10]],"manual":"How the radius changes between the two ends is up to the app, so we compare the volume by hand (about 5990.7 mm\u00b3 if the radius grows evenly from R1 at the bottom to R3 at the top)."}},{"id":"P04e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":null,"bbox":[[-10,-15,0],[10,15,10]],"manual":"By symmetry, the evenly varying fillet has the same volume as P04d (about 5990.7 mm\u00b3), so we compare the volume by hand."}},{"id":"P05a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5990,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P05b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5977.5,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P05c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5980,"bbox":[[-10,-15,0],[10,15,10]],"hints":[{"volume":5960,"text":"Both distances look like 2. Distance 1 is 1, Distance 2 is 2."}]}},{"id":"P05d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5980,"bbox":[[-10,-15,0],[10,15,10]],"manual":"Flip swaps the 1 and the 2 between the faces, so its numbers match your P05c on purpose; we check by hand that the 2 is on the other face. P05d must not be the same as P05c.","hints":[{"volume":5960,"text":"Both distances look like 2. Distance 1 is 1, Distance 2 is 2."}]}},{"id":"P05e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5976.91,"bbox":[[-10,-15,0],[10,15,10]],"hints":[{"volume":5930.72,"text":"The cut is 2 \u00d7 3.46, not 2 \u00d7 1.15: the angle looks like 60\u00b0, or it was measured from the other face. Check the Angle is 30; if it is, write on the card that the app measured it from the other face."},{"volume":5960,"text":"Both sides of the cut look like 2: the angle may still be 45\u00b0. Set the Angle to 30."}]}},{"id":"P05f","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5976.91,"bbox":[[-10,-15,0],[10,15,10]],"manual":"Flip moves the 2 to the other face, so its numbers match your P05e on purpose; we check by hand that the 2 runs along the other face. P05f must not be the same as P05e.","hints":[{"volume":5930.72,"text":"The cut is 2 \u00d7 3.46, not 2 \u00d7 1.15: the angle looks like 60\u00b0, or it was measured from the other face. Check the Angle is 30; if it is, write on the card that the app measured it from the other face."},{"volume":5960,"text":"Both sides of the cut look like 2: the angle may still be 45\u00b0. Set the Angle to 30."}]}},{"id":"P06a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":2098.5,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P06b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":2672,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P07a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":11623.01,"bbox":[[0,0,0],[60,40,5]]}},{"id":"P07b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":11497.35,"bbox":[[0,0,0],[60,40,5]]}},{"id":"P08a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":13288.94,"bbox":[[-30,-30,0],[30,30,5]]}},{"id":"P08b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":13006.19,"bbox":[[-30,-30,0],[30,30,5]]}},{"id":"P09a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6250,"bbox":[[-10,-20,0],[10,20,10]]}},{"id":"P09b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6300,"bbox":[[-10,-20,0],[10,20,10]]}},{"id":"P10a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":825.71}},{"id":"P10b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":1290.17}},{"id":"P11a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"bbox":[[-10,-10,0],[10,10,30]]}},{"id":"P11b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"bbox":[[-10,-10,0],[10,10,40]]}},{"id":"P12a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"size":[20,30,10]}},{"id":"P12b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":9375,"size":[25,30,12.5]}},{"id":"P13a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":392.7,"bbox":[[-5,-5,15],[5,5,20]]}},{"id":"P13b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":392.7,"bbox":[[-5,-5,20],[5,5,25]]}},{"id":"P14a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":299.43}},{"id":"P14b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":318.09}},{"id":"P15a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P15b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P16a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":392.7,"size":[5,5,20]}},{"id":"S01a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":12000,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S01b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2.5,"bend_radius":1,"k_factor":0.44},"volume":15000,"bbox":[[0,0,0],[100,60,2.5]]}},{"id":"S02a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32,"bbox":[[0,0,0],[100,null,20]]}},{"id":"S02b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":16428.32,"bbox":[[0,0,0],[100,null,25]]}},{"id":"S02c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"The volume depends on the option you picked; we compare it by hand."}},{"id":"S02d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"The volume depends on the option you picked; we compare it by hand."}},{"id":"S02e","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"The volume depends on the option you picked; we compare it by hand."}},{"id":"S02f","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[100,null,20]],"manual":"A part-width flange adds bend reliefs at its ends; we compare it by hand."}},{"id":"S02g","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[100,null,20]],"manual":"A part-width flange adds bend reliefs at its ends; we compare it by hand."}},{"id":"S02h","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32,"bbox":[[0,0,0],[100,null,20]],"manual":"The relief depth doesn't change this part's shape, so we check the setting in the file by hand."}},{"id":"S02i","scripted":false,"why_not":"Installed ordered Solid Edge 2026 has no bend-transition choice for a flange: probed on a real install (2026-11-22) the members of Flange (50), MultiEdgeFlange (59) and ContourFlange (64), the 26 arguments of MultiEdgeFlanges.Add and Flanges.Add, and the 26 sheet-metal rules of the document; none selects how the bends of a flange meet (the only member with Transition in its name on the sheet-metal document switches the solution manager), and a COM setter probe of a BendTransition member was rejected","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"We check the bend transition by hand."}},{"id":"S03a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03e","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03f","scripted":false,"why_not":"Probed 2026 CE full-width/default round bend relief with the specified circular corner relief leaves this twin identical to S03a (volume, faces, bounds and vertex fingerprint); cannot satisfy differs_from while preserving the requested defaults","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S04a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":16970.8}},{"id":"S04b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":17027.88}},{"id":"S04c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"A double hem has values the recipe leaves as they come; we check it by hand.","differs_from":"a"}},{"id":"S04d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"A teardrop hem has values the recipe leaves as they come; we check it by hand.","differs_from":"a"}},{"id":"S04e","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"A rolled hem has values the recipe leaves as they come; we check it by hand.","differs_from":"a"}},{"id":"S04f","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":16970.8,"manual":"Folding the hem the other way keeps the same size and volume, so we check the direction in the file by hand."}},{"id":"S04g","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"A longer hem has values the recipe leaves as they come; we check it by hand.","differs_from":"a"}},{"id":"S05a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}],"flat":[116.95,76.95]}},{"id":"S06a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32}},{"id":"S06b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32}},{"id":"S06c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32,"manual":"The relief width doesn't change this part's size or volume, so we check the setting in the file by hand."}},{"id":"S06d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32,"manual":"The relief shape doesn't change this part's size or volume, so we check the setting in the file by hand."}},{"id":"S07a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11996.14,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S07b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11989.27,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S07c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11984.55,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S13a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11943.45,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S13b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11830.35,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S13c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11660.71,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S13d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11660.71,"bbox":[[0,0,0],[100,60,2]],"flat":[100,60]}},{"id":"A01a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A01b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A01c","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A01d","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A01e","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A02a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A02b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A03a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A03b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A04a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A04b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A05a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A05b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A06a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A06b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A07a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A07b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A08a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A08b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A09a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A09b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A10a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A10b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"S08a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"manual":"The size depends on which side the thickness went; we compare it by hand."}},{"id":"S08b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"manual":"The size depends on which side the thickness went; we compare it by hand."}},{"id":"S09a","scripted":false,"why_not":"Contour flange on an existing edge: ContourFlanges.Add (22 arguments, the last is the chained edge set) was probed on Solid Edge 2026 with the open profile, the edge and the end-of-edge or finite extent, but the first five arguments are required and the call was not accepted with the values tried (ContourFlanges.Add flags: nine required, then optional; the last probe failed on the relief enum name), so no working call is confirmed; the base contour flange (Models.AddBaseContourFlange) is confirmed and used for S08","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"bbox":[[0,null,0],[100,null,null]],"manual":"The flange shape depends on the edge options; we compare it by hand."}},{"id":"S09b","scripted":false,"why_not":"Contour flange on an existing edge: ContourFlanges.Add (22 arguments, the last is the chained edge set) was probed on Solid Edge 2026 with the open profile, the edge and the end-of-edge or finite extent, but the first five arguments are required and the call was not accepted with the values tried (ContourFlanges.Add flags: nine required, then optional; the last probe failed on the relief enum name), so no working call is confirmed; the base contour flange (Models.AddBaseContourFlange) is confirmed and used for S08","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"bbox":[[0,null,0],[100,null,null]],"manual":"The flange shape depends on the edge options; we compare it by hand."}},{"id":"S10a","scripted":false,"why_not":"Probed on Solid Edge 2026: Bends.Add takes one bend-line profile sketched on a flat face, an angle, a fixed side, a moving side and a direction, and folds that one sheet about the line (a 100 x 60 plate with a line at y 30 folded 90 degrees gave bounds y 28.477 to 60, z 0 to 31.523); Tabs has only AddTab (one more flat face), and no member of Bends, Tabs, Flanges, ContourFlanges or Unbends takes two separate faces and joins them with a bend","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"bbox":[[0,0,0],[100,null,30]],"manual":"The bend depends on its options; we compare it by hand."}},{"id":"S11a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"volume":15390.62,"bbox":[[0,0,0],[100,76.95,2]]}},{"id":"S11b","scripted":false,"why_not":"Refold: Unbends.Add works (S11a measured 15390.619 mm3, flat to y 76.953) but Rebends.Add(pBends) on Solid Edge 2026 rejected the unbend feature, its array, the flange and an array of the flange (invalid cast or no such interface), and accepted one face of the unbend feature without refolding (volume stayed 15390.619 mm3, flat), so no confirmed call refolds the bend","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"volume":15428.32,"bbox":[[0,0,0],[100,null,20]]}},{"id":"S12a","scripted":false,"why_not":"Refold: Unbends.Add works (S11a measured 15390.619 mm3, flat to y 76.953) but Rebends.Add(pBends) on Solid Edge 2026 rejected the unbend feature, its array, the flange and an array of the flange (invalid cast or no such interface), and accepted one face of the unbend feature without refolding (volume stayed 15390.619 mm3, flat), so no confirmed call refolds the bend","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"volume":14780.78,"bbox":[[0,0,0],[100,null,20]]}},{"id":"S14a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{}},{"id":"S15a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{}},{"id":"S15b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{}},{"id":"X01a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":2000,"bbox":[[0,0,0],[50,10,5]]}},{"id":"X01b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":2000,"bbox":[[0,0,0],[50,10,5]]}},{"id":"X01c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":1000,"bbox":[[30,0,0],[50,10,5]]}},{"id":"X02a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5607.3,"bbox":[[-20,-15,0],[20,15,5]],"hints":[{"volume":6000,"text":"The block is solid: the extrude took the disc too. Take only the region between the circle and the rectangle."}]}},{"id":"X02b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":392.7,"bbox":[[-5,-5,0],[5,5,5]]}},{"id":"X02c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-20,-15,0],[20,15,5]]}},{"id":"X03a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":500,"bbox":[[20,10,0],[30,20,5]]}},{"id":"X03b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":3000,"bbox":[[0,0,0],[30,20,5]]}},{"id":"X03c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5500,"bbox":[[0,0,0],[50,30,5]]}},{"id":"X04a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6500,"bbox":[[-10,-15,0],[10,15,15]]}},{"id":"X04b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5700,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"X05a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[0,0,0],[50,20,10]]}},{"id":"X05b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":8000,"bbox":[[0,0,0],[50,20,15]]}},{"id":"X06a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":785.4,"bbox":[[-10,0,0],[10,10,5]]}},{"id":"X06b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":785.4,"bbox":[[-10,0,0],[10,10,5]]}},{"id":"X06c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":1392.7,"bbox":[[-15,-5,0],[15,5,5]]}},{"id":"X07a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"X07b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"X08a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5980.69,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"X08b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5946.35,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"X09a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"bbox":[[null,null,0],[null,null,5]]}},{"id":"X10a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10f","scripted":false,"why_not":"Measured on Solid Edge 2026 (z87): the helix protrusion call (Models.AddFiniteBaseHelix) with a zero height still builds a helix pitch x turns tall, so it makes no flat spiral; with a taper angle or taper by ratio it adds no solid at all; and HelicalCurves.AddSpiralCurve (the flat spiral curve, all three of its methods) fails with an invalid index because a new part has no reference axis to give it (RefAxes.Count is 0)","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10g","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X11a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X11b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X12a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X12b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X12c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X13a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X13b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X14a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X14b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X15a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X15b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"E01a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"E01b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,-5],[10,15,5]]}},{"id":"E01c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":8400,"bbox":[[-10,-15,-4],[10,15,10]]}},{"id":"E01d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":7200,"bbox":[[-10,-15,0],[10,15,12]]}},{"id":"E01e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":9000,"bbox":[[-10,-15,-3],[10,15,12]]}},{"id":"E01f","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5572.76,"bbox":[[-10,-15,0],[10,15,10]],"hints":[{"volume":6447.65,"text":"The taper went outward, so the block widens as it rises. Use \u22125\u00b0 (or flip the taper) so it narrows."}]}},{"id":"E02a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":9015.93,"bbox":[[-10,-15,0],[10,15,15]],"hints":[{"volume":7005.31,"text":"The cylinder joined the block. For a, the operation is New Solid, so it stays a second body."}]}},{"id":"E02b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":7005.31,"bbox":[[-10,-15,0],[10,15,15]]}},{"id":"E02c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":3989.38,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"E02d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":2010.62,"bbox":[[-8,-8,0],[8,8,10]]}},{"id":"E02e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":3989.38,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"E03a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":60000,"bbox":[[0,0,0],[100,60,10]],"hints":[{"volume":18000,"text":"Only the x 0\u202630 side is left. For a, the method is Split Solid, so both bodies stay."},{"volume":42000,"text":"Only the x 30\u2026100 side is left. For a, the method is Split Solid, so both bodies stay."}]}},{"id":"E03b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":18000,"bbox":[[0,0,0],[30,60,10]],"hints":[{"volume":42000,"text":"The wrong side was removed: b keeps x 0\u202630 and removes the +X side."}]}},{"id":"E03c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":42000,"bbox":[[30,0,0],[100,60,10]],"hints":[{"volume":18000,"text":"The wrong side was removed: c keeps x 30\u2026100 and removes the \u2212X side."}]}},{"id":"E03d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":60000,"bbox":[[0,0,0],[100,60,10]],"manual":"Splitting with a surface gives the same bodies as the work plane, so we check the method in the file by hand."}},{"id":"E03e","scripted":false,"why_not":"Built and measured on Solid Edge 2026 (z87): Splits.Add with the extruded surface as tool (its construction body) splits the block into the same two bodies as the plane tool of E03a (volume 60000, bounds 0 to 100, 12 faces, same vertices), so the recipe check that this twin must differ from E03a cannot pass","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":60000,"manual":"Splitting with a surface gives the same two solids as the work plane (the surface is removed afterwards), so it looks the same as E03a and we check the method in the file by hand."}},{"id":"D01a","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F01a","stem":"F01a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"F01a.par","parts":[{"id":"F01a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F01a","views":[{"type":"base","orientation":"Front","scale":"1:1"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D01b","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F01a","stem":"F01a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"F01a.par","parts":[{"id":"F01a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F01a","views":[{"type":"base","orientation":"Front","scale":"1:1"},{"type":"projected","orientation":"Top"},{"type":"projected","orientation":"Right"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D01c","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F01a","stem":"F01a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"F01a.par","parts":[{"id":"F01a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F01a","views":[{"type":"base","orientation":"Front","scale":"1:1"},{"type":"projected","orientation":"isometric"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D01d","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F01a","stem":"F01a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"F01a.par","parts":[{"id":"F01a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A3","orientation":"portrait_if_available","model":"F01a","views":[{"type":"base","orientation":"Front","scale":"1:1"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D01e","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F01a","stem":"F01a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"F01a.par","parts":[{"id":"F01a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F01a","views":[{"type":"base","orientation":"Front","scale":"1:1"},{"type":"detail","center":"base_top_right_corner","diameter":5,"scale":"2:1"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D01f","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F01a","stem":"F01a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"F01a.par","parts":[{"id":"F01a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F01a","views":[{"type":"base","orientation":"Front","scale":"1:1"}],"dimensions":[{"type":"linear","value":20,"axis":"width"},{"type":"linear","value":10,"axis":"height"}],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D01g","scripted":false,"why_not":"The note needs a leader to the top edge: Leaders.Add and Leaders.AddByConnect leave the Draft document unsaveable (Solid Edge 2026 raised \"TabletPC inking error code. Initialization failure\" (HRESULT 0x80040223) on the test machine), and a callout balloon has not read back right yet","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{}},{"id":"D01h","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F01a","stem":"F01a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"F01a.par","parts":[{"id":"F01a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F01a","views":[{"type":"base","orientation":"Front","scale":"1:1"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":{"title":"D01H","part_number":"P-001","designer":"VOL"},"export":null,"edit":null,"update":false}},{"id":"D02a","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F01a","stem":"F01a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"F01a.par","parts":[{"id":"F01a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F01a","views":[{"type":"base","orientation":"Front","scale":"1:1"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]},{"number":2,"size":"A4","orientation":"landscape","model":"F01a","views":[{"type":"base","model":"F01a","orientation":"Top","scale":"1:1"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D03a","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F04a","stem":"F04a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"},{"type":"hole","at":[0,0,10],"on_face":{"face":{"contains":[0,0,10],"normal":"+Z"}},"hole_type":"simple","dia":5,"through_all":true}],"file":"F04a.par","parts":[{"id":"F04a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"},{"type":"hole","at":[0,0,10],"on_face":{"face":{"contains":[0,0,10],"normal":"+Z"}},"hole_type":"simple","dia":5,"through_all":true}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F04a","views":[{"type":"base","orientation":"Front","scale":"1:1"},{"type":"section","label":"A-A","line":{"x":0,"direction":"vertical"},"placement":"beside"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D03b","scripted":false,"why_not":"Dimensioning across the hole in the section view: Dimensions.AddDistanceBetweenObjects on the two hole wall edges read 10 mm, not 5, so the dimension is not made","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{}},{"id":"D03c","scripted":false,"why_not":"Dimensioning across the hole in the section view reads 10 mm, not 5, and no centerline call has been checked","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{}},{"id":"D04a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":9608.63,"bbox":[[0,0,0],[40,30,30]]}},{"id":"D05a","scripted":false,"why_not":"The hole centre dimension: Dimensions.AddDistanceBetweenObjects from the left edge to the hole circle centre in the projected view read 15 mm, not 25","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{}},{"id":"D06a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":21214.6,"bbox":[[0,0,0],[60,40,10]]}},{"id":"D07a","scripted":false,"why_not":"The radial and angular dimensions: a Dimensions call raised the TabletPC inking error (Solid Edge 2026 raised \"TabletPC inking error code. Initialization failure\" (HRESULT 0x80040223) on the test machine) before the sheet was saved","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{}},{"id":"D08a","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F10a","stem":"F10a","kind":"assembly","ops":[{"type":"assembly","component":{"name":"block","grounded":true,"ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}},{"type":"assembly","component":{"name":"pin","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"circle","c":[0,0,0],"r":2.5}],"dims":true},{"type":"extrude","profile":"last","distance":20,"direction":"+","op":"new","extent":"distance"}]}},{"type":"app_specific","app":"fusion","op":"joint","params":{"type":"rigid","a":{"component":"pin","at":[0,0,0]},"b":{"component":"block","at":[0,0,10]},"axis":"Z"}}],"file":"F10a.asm","parts":[{"id":"F10a-block","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]},{"id":"F10a-pin","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"circle","c":[0,0,0],"r":2.5}],"dims":true},{"type":"extrude","profile":"last","distance":20,"direction":"+","op":"new","extent":"distance"}]}],"components":[{"name":"block","file":"F10a-block.par","at":[0,0,0],"grounded":true},{"name":"pin","file":"F10a-pin.par","at":[0,0,10],"grounded":false}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F10a","views":[{"type":"base","orientation":"Front","scale":"1:1"}],"dimensions":[],"note":null,"parts_list":{"placement":"top_right"},"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D08b","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F10a","stem":"F10a","kind":"assembly","ops":[{"type":"assembly","component":{"name":"block","grounded":true,"ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}},{"type":"assembly","component":{"name":"pin","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"circle","c":[0,0,0],"r":2.5}],"dims":true},{"type":"extrude","profile":"last","distance":20,"direction":"+","op":"new","extent":"distance"}]}},{"type":"app_specific","app":"fusion","op":"joint","params":{"type":"rigid","a":{"component":"pin","at":[0,0,0]},"b":{"component":"block","at":[0,0,10]},"axis":"Z"}}],"file":"F10a.asm","parts":[{"id":"F10a-block","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]},{"id":"F10a-pin","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"circle","c":[0,0,0],"r":2.5}],"dims":true},{"type":"extrude","profile":"last","distance":20,"direction":"+","op":"new","extent":"distance"}]}],"components":[{"name":"block","file":"F10a-block.par","at":[0,0,0],"grounded":true},{"name":"pin","file":"F10a-pin.par","at":[0,0,10],"grounded":false}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F10a","views":[{"type":"base","orientation":"Front","scale":"1:1"}],"dimensions":[],"note":null,"parts_list":{"placement":"top_right"},"balloons":["block","pin"],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D09a","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"D09-part","stem":"D09a-D09-part","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"D09a-D09-part.par","parts":[{"id":"D09a-D09-part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"D09-part","views":[{"type":"base","orientation":"Front","scale":"1:1"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D09b","scripted":false,"why_not":"Editing the part after the drawing: ExtrudedProtrusion has no Length member; the Depth member has not been read back after the update yet","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{}}]
'@
[SolidEdgeFixtureBuilder]::Run($OutputFolder, $designs)
Add-Type -AssemblyName System.IO.Compression.FileSystem
$run = [SolidEdgeFixtureBuilder]::RunFolder
[IO.Compression.ZipFile]::CreateFromDirectory($run, ($run + '.zip'), [IO.Compression.CompressionLevel]::Optimal, $true)
$zip = $run + '.zip'
$rows = @()
try { $rows = @(Get-Content -Raw -Path (Join-Path $run 'results.json') | ConvertFrom-Json) } catch { }
$built = @($rows | Where-Object { $_.status -eq 'ok' }).Count
$notScripted = @($rows | Where-Object { $_.status -eq 'not_scripted' }).Count
$failed = $rows.Count - $built - $notScripted
$plural = if ($rows.Count -eq 1) { '' } else { 's' }
Write-Output ('Output folder: ' + $run)
Write-Output ([string]$rows.Count + ' recipe' + $plural + ': ' + $built + ' built, ' + $failed + ' failed, ' + $notScripted + ' not scripted (details in FixtureBuilder.log).')
Write-Output 'Next: send this zip to Dutchy in a Discord direct message:'
Write-Output $zip
# A person at a console gets the zip selected in Explorer; FIXTURE_UNATTENDED=1, a redirected or a scheduled run never opens a window.
# This script attaches to the Solid Edge you started; it never starts, shows or hides it.
if ($env:FIXTURE_UNATTENDED -ne '1' -and [Environment]::UserInteractive -and -not [Console]::IsOutputRedirected -and -not [Console]::IsInputRedirected) {
    try { Start-Process -FilePath 'explorer.exe' -ArgumentList ('/select,"' + $zip + '"') } catch { }
}
