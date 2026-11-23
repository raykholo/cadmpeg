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
    Public Const BuilderVersion As String = "2026.11.23.2"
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

    Public Sub Run(ByVal output As String, ByVal payload As String)
1546: Dim app As Object = System.Runtime.InteropServices.Marshal.GetActiveObject("SolidEdge.Application")
1547: Dim oldAlerts As Boolean = CBool(app.DisplayAlerts)
1548: Dim serializer As New JavaScriptSerializer()
        serializer.MaxJsonLength = Integer.MaxValue
1550: Dim rows As New List(Of Object)()
        acceptedMeasurements.Clear()
        Try
            app.DisplayAlerts = False
1554: Dim version As String = CStr(app.Version)
1555: Dim parts As String() = version.Split("."c)
1556: If parts.Length <> 4 Then Throw New Exception("Expected Solid Edge aa.bb.cc.dd version")
1557: Dim build As String = parts(2) & "." & parts(3)
            ' Never reuse, empty or overwrite an existing folder: take the first free build_solidedge-<version>[-n].
1559: Dim stem As String = "build_solidedge-SolidEdge-" & BuilderVersion
1560: Dim attempt As Integer = 1
            Do
                RunFolder = Path.Combine(output, If(attempt = 1, stem, stem & "-" & CStr(attempt)))
1563: If Not Directory.Exists(RunFolder) AndAlso Not File.Exists(RunFolder) AndAlso Not File.Exists(RunFolder & ".zip") Then Exit Do
                attempt += 1
            Loop
            Directory.CreateDirectory(RunFolder)
            RunFolder = Path.GetFullPath(RunFolder)
            LogMessage("Output folder: " & RunFolder)
            For Each design As Object In CType(serializer.DeserializeObject(payload), Object())
1570: Dim id As String = CStr(design("id"))
                currentRecipe=id
1572: Dim row As New Dictionary(Of String, Object) From {{"id", id}, {"app", "SolidEdge"}, {"version", version}, {"build", build}, {"output", System.IO.Path.GetFileName(RunFolder)}, {"status", "not_scripted"}, {"error", CStr(design("why_not"))}, {"files", New String() {}}, {"seconds", 0.0}}
1573: Dim nativeSuffix As String = CStr(design("suffix"))
1574: Dim clock As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
1575: Dim doc As Object = Nothing
                Try
1577: If CBool(design("scripted")) Then
1578: stepName = "Documents.Add"
1579: doc = app.Documents.Add(CStr(design("progid")))
1580: stepName = "ModelingMode"
1581: If CStr(design("suffix")) <> ".asm" Then doc.ModelingMode = 2
1582: stepName = "runtime interop"
                        InitializeInterop(app)
1584: If nativeSuffix=".asm" Then
                            stepName="privacy/initial assembly save"
1586: BlankProperties(doc)
1587: doc.SaveAs(Path.Combine(RunFolder,id & nativeSuffix))
                        End If
1589: BuildDesign(doc, id)
1590: If nativeSuffix=".asm" Then row("measured")=New Dictionary(Of String,Object) From {{"components",CInt(doc.Occurrences.Count)},{"relationships",CInt(doc.Relations3d.Count)},{"joints",jointRecords.ToArray()}}
1591: stepName = "measure/expect"
1592: If nativeSuffix <> ".asm" Then
1593: Dim measured As Dictionary(Of String, Object) = MeasurePart(doc)
1594: If nativeSuffix=".psm" Then MeasureSheet(doc,measured)
                            row("measured") = measured
1596: Dim misses As List(Of String) = CompareExpected(measured, design("expect"))
                            CompareTwin(id,measured,design("expect"),misses)
                            row("mismatches") = misses
1599: If misses.Count > 0 Then
                                row("status") = "fail"
1601: Throw New Exception(String.Join("; ", misses.ToArray()))
                            End If
                        End If
1604: stepName = "privacy/native"
1605: BlankProperties(doc)
1606: stepName = "SaveAs/native"
1607: doc.SaveAs(Path.Combine(RunFolder, id & nativeSuffix))
1608: stepName = "privacy/STEP"
1609: BlankProperties(doc)
1610: stepName = "SaveAs/STEP"
1611: doc.SaveAs(Path.Combine(RunFolder, id & ".step"))
                        For Each suffix As String In New String() {nativeSuffix, ".step"}
1613: Dim saved As New FileInfo(Path.Combine(RunFolder, id & suffix))
1614: If Not saved.Exists OrElse saved.Length = 0 Then Throw New Exception("Save did not produce " & id & suffix)
                        Next
                        row("status") = "ok"
                        row("error") = ""
                        row("files") = New String() {id & nativeSuffix, id & ".step"}
1619: If nativeSuffix<>".asm" Then acceptedMeasurements(id)=CType(row("measured"),Dictionary(Of String,Object))
                    End If
                Catch ex As Exception
                    LogDispatchFailure(ex, stepName)
1623: Dim location As Integer = Erl()
1624: If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
1625: Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex)
                    File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
1627: If CStr(row("status")) <> "fail" Then row("status") = If(ex.Data.Contains("ExpectationMismatch"),"fail","failed")
1628: If nativeSuffix=".asm" Then row("joints")=jointRecords.ToArray()
                    row("error") = errorText
                Finally
1631: If doc IsNot Nothing Then
                        Try
1633: stepName = "Close"
1634: doc.Close(False, System.Reflection.Missing.Value, False)
                        Catch ex As Exception
1636: Dim errorText As String = id & ": Close: line " & CStr(Erl()) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = If(CStr(row("error")) = "", errorText, CStr(row("error")) & "; " & errorText)
                        End Try
                    End If
1642: If CStr(row("status")) = "ok" Then
                        Try
                            Readback(app, id, nativeSuffix, row)
                        Catch ex As Exception
1646: Dim location As Integer = Erl()
1647: If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
1648: Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = errorText
                        End Try
                    End If
1654: If CStr(row("status")) = "failed" OrElse CStr(row("status")) = "fail" Then
                        ' Close first: Windows may lock a partially saved document.
                        For Each suffix As String In New String() {nativeSuffix, ".step"}
                            Try
                                File.Delete(Path.Combine(RunFolder, id & suffix))
                            Catch ex As Exception
1660: Dim errorText As String = id & ": cleanup: line " & CStr(Erl()) & ": " & SafeError(ex)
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
1682: Dim arc10, arc6, arc8, axial18, axis12, axis7, axisline11, axisline6, bend18, chamfer14, chamfer15, chamfer16, circle10, circle14, circle15, circle16, circle4, circle5, componentmodel12, componentmodel15, componentmodel19, componentmodel22, componentmodel6, componentmodel9, corner13, diagnostic13, diagnostic16, dimension11, dimension12, dimension13, dimension14, dimension15, dimension16, dimension17, dimension18, dimension19, dimension20, dimension21, dimension22, dimension24, dimension25, dimension5, dimension6, dimension7, dimension8, dimension9, edge10, edge12, edge13, edge14, edge15, edge16, edge23, edge26, edge27, edge28, edge29, edge7, extent13, face10, face12, face13, face14, face15, face16, face17, face19, face20, face23, face7, face9, feature10, feature12, feature14, feature16, feature18, feature19, feature20, feature22, feature24, feature25, feature27, feature7, feature8, feature9, filename1, filename4, flange14, flange17, ground3, ground6, hem17, hole16, hole19, hole20, hole24, hole26, holedata15, holedata18, holedata19, holedata23, holedata25, line10, line11, line12, line13, line14, line15, line16, line17, line18, line19, line20, line21, line22, line23, line4, line5, line6, line7, line8, line9, mirror20, mirror27, mirror28, mirror33, model, occurrence2, occurrence5, path1, pattern19, pattern22, pattern23, plane1, plane10, plane11, plane12, plane13, plane14, plane15, plane16, plane17, plane18, plane19, plane2, plane20, plane21, plane22, plane24, plane25, plane26, plane27, plane3, plane32, plane4, plane5, point13, point16, point17, point21, point23, profile12, profile13, profile14, profile15, profile16, profile19, profile20, profile22, profile3, profile4, profile7, ps11, ps12, ps13, ps14, ps15, ps18, ps19, ps2, ps21, ps3, ps6, reference11, reference14, reference17, reference21, reference24, reference8, relation12, relation25, round13, round14, round15, round16, round17, round30, spline4, thinwall13, unbend16, validation10, validation12, validation14, validation16, validation17, validation18, validation21, validation22, validation23, validation24, validation26, validation5, validation6, validation7, validation8, vertex14, vertex15, volume11, volume12, volume13, volume14, volume15, volume16, volume17, volume18, volume19, volume20, volume21, volume23, volume24, volume25, volume26, volume27, volume28, volume29, volume31, volume34, volume6, volume7, volume8, volume9, width114, width215 As Object
1683: Dim array1, array10, array100, array101, array102, array103, array104, array105, array106, array107, array108, array109, array11, array110, array111, array112, array113, array114, array115, array116, array117, array118, array119, array12, array120, array121, array122, array123, array124, array125, array126, array127, array128, array129, array13, array130, array131, array132, array133, array134, array135, array136, array137, array138, array139, array14, array140, array141, array142, array143, array144, array145, array146, array147, array148, array149, array15, array150, array151, array152, array153, array154, array155, array156, array157, array158, array159, array16, array160, array161, array162, array163, array164, array165, array166, array167, array168, array169, array17, array170, array171, array172, array173, array174, array175, array176, array177, array178, array179, array18, array180, array181, array182, array183, array184, array185, array186, array187, array188, array189, array19, array190, array191, array192, array193, array194, array195, array196, array197, array198, array199, array2, array20, array200, array201, array202, array203, array204, array205, array206, array207, array208, array21, array22, array23, array24, array25, array26, array27, array28, array29, array3, array30, array31, array32, array33, array34, array35, array36, array37, array38, array39, array4, array40, array41, array42, array43, array44, array45, array46, array47, array48, array49, array5, array50, array51, array52, array53, array54, array55, array56, array57, array58, array59, array6, array60, array61, array62, array63, array64, array65, array66, array67, array68, array69, array7, array70, array71, array72, array73, array74, array75, array76, array77, array78, array79, array8, array80, array81, array82, array83, array84, array85, array86, array87, array88, array89, array9, array90, array91, array92, array93, array94, array95, array96, array97, array98, array99 As Array
        Try
        flangeDiagnosticText = ""
        jointRecords.Clear()
        Select Case id
            Case "P01a"
1689: stepName = "helpers.BasePlane"
1690: plane1 = BasePlane(doc, "XY")
1691: stepName = "doc.ProfileSets.Add"
1692: ps2 = doc.ProfileSets.Add()
1693: stepName = "ps2.Profiles.Add"
1694: profile3 = ps2.Profiles.Add(plane1)
1695: stepName = "profile3.Lines2d.AddBy2Points"
1696: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1697: stepName = "profile3.Lines2d.AddBy2Points"
1698: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1699: stepName = "profile3.Lines2d.AddBy2Points"
1700: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1701: stepName = "profile3.Lines2d.AddBy2Points"
1702: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1703: stepName = "profile3.Relations2d.AddKeypoint"
1704: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1705: stepName = "profile3.Relations2d.AddKeypoint"
1706: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1707: stepName = "profile3.Relations2d.AddKeypoint"
1708: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1709: stepName = "profile3.Relations2d.AddKeypoint"
1710: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1711: stepName = "profile3.Relations2d.AddFix"
1712: profile3.Relations2d.AddFix(line4)
1713: stepName = "profile3.Relations2d.AddFix"
1714: profile3.Relations2d.AddFix(line6)
1715: stepName = "profile3.Dimensions.Constraint"
1716: profile3.Dimensions.Constraint = False
1717: stepName = "profile3.Dimensions.AddLength"
1718: dimension8 = profile3.Dimensions.AddLength(line4)
1719: stepName = "profile3.Dimensions.AddLength"
1720: dimension9 = profile3.Dimensions.AddLength(line5)
1721: stepName = "profile3.End"
1722: validation10 = profile3.[End](12)
1723: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1724: stepName = "profile3.Visible"
1725: profile3.Visible = False
1726: stepName = "helpers.BodyVolume"
1727: volume11 = BodyVolume(doc)
1728: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1729: array1 = TypedArray("Profile", New Object() {profile3})
1730: model = doc.Models.AddFiniteExtrudedProtrusion(1, array1, PlaneSide(plane1, 2, 2), 0.01)
1731: stepName = "helpers.CheckFeature"
1732: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1733: stepName = "model.ExtrudedProtrusions.Item"
1734: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P01b"
1736: stepName = "helpers.BasePlane"
1737: plane1 = BasePlane(doc, "XY")
1738: stepName = "doc.ProfileSets.Add"
1739: ps2 = doc.ProfileSets.Add()
1740: stepName = "ps2.Profiles.Add"
1741: profile3 = ps2.Profiles.Add(plane1)
1742: stepName = "profile3.Lines2d.AddBy2Points"
1743: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1744: stepName = "profile3.Lines2d.AddBy2Points"
1745: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1746: stepName = "profile3.Lines2d.AddBy2Points"
1747: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1748: stepName = "profile3.Lines2d.AddBy2Points"
1749: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1750: stepName = "profile3.Relations2d.AddKeypoint"
1751: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1752: stepName = "profile3.Relations2d.AddKeypoint"
1753: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1754: stepName = "profile3.Relations2d.AddKeypoint"
1755: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1756: stepName = "profile3.Relations2d.AddKeypoint"
1757: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1758: stepName = "profile3.Relations2d.AddFix"
1759: profile3.Relations2d.AddFix(line4)
1760: stepName = "profile3.Relations2d.AddFix"
1761: profile3.Relations2d.AddFix(line6)
1762: stepName = "profile3.Dimensions.Constraint"
1763: profile3.Dimensions.Constraint = False
1764: stepName = "profile3.Dimensions.AddLength"
1765: dimension8 = profile3.Dimensions.AddLength(line4)
1766: stepName = "profile3.Dimensions.AddLength"
1767: dimension9 = profile3.Dimensions.AddLength(line5)
1768: stepName = "profile3.End"
1769: validation10 = profile3.[End](12)
1770: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1771: stepName = "profile3.Visible"
1772: profile3.Visible = False
1773: stepName = "helpers.BodyVolume"
1774: volume11 = BodyVolume(doc)
1775: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1776: array2 = TypedArray("Profile", New Object() {profile3})
1777: model = doc.Models.AddFiniteExtrudedProtrusion(1, array2, PlaneSide(plane1, 2, 2), 0.012)
1778: stepName = "helpers.CheckFeature"
1779: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1780: stepName = "model.ExtrudedProtrusions.Item"
1781: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P02a"
1783: stepName = "helpers.BasePlane"
1784: plane1 = BasePlane(doc, "XZ")
1785: stepName = "doc.ProfileSets.Add"
1786: ps2 = doc.ProfileSets.Add()
1787: stepName = "ps2.Profiles.Add"
1788: profile3 = ps2.Profiles.Add(plane1)
1789: stepName = "profile3.Lines2d.AddBy2Points"
1790: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
1791: stepName = "profile3.Lines2d.AddBy2Points"
1792: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
1793: stepName = "profile3.Lines2d.AddBy2Points"
1794: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
1795: stepName = "profile3.Lines2d.AddBy2Points"
1796: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
1797: stepName = "profile3.Relations2d.AddKeypoint"
1798: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1799: stepName = "profile3.Relations2d.AddKeypoint"
1800: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1801: stepName = "profile3.Relations2d.AddKeypoint"
1802: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1803: stepName = "profile3.Relations2d.AddKeypoint"
1804: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1805: stepName = "profile3.Relations2d.AddFix"
1806: profile3.Relations2d.AddFix(line4)
1807: stepName = "profile3.Relations2d.AddFix"
1808: profile3.Relations2d.AddFix(line6)
1809: stepName = "profile3.Dimensions.Constraint"
1810: profile3.Dimensions.Constraint = False
1811: stepName = "profile3.Dimensions.AddLength"
1812: dimension8 = profile3.Dimensions.AddLength(line4)
1813: stepName = "profile3.Dimensions.AddLength"
1814: dimension9 = profile3.Dimensions.AddLength(line5)
1815: stepName = "profile3.End"
1816: validation10 = profile3.[End](12)
1817: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1818: stepName = "profile3.Visible"
1819: profile3.Visible = False
1820: stepName = "profile3.Lines2d.AddBy2Points"
1821: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
1822: stepName = "profile3.SetAxisOfRevolution"
1823: axis12 = profile3.SetAxisOfRevolution(axisline11)
1824: stepName = "helpers.BodyVolume"
1825: volume13 = BodyVolume(doc)
1826: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
1827: array3 = TypedArray("Profile", New Object() {profile3})
1828: model = doc.Models.AddFiniteRevolvedProtrusion(1, array3, axis12, 2, 6.283185307179586)
1829: stepName = "helpers.CheckFeature"
1830: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
1831: stepName = "model.RevolvedProtrusions.Item"
1832: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P02b"
1834: stepName = "helpers.BasePlane"
1835: plane1 = BasePlane(doc, "XZ")
1836: stepName = "doc.ProfileSets.Add"
1837: ps2 = doc.ProfileSets.Add()
1838: stepName = "ps2.Profiles.Add"
1839: profile3 = ps2.Profiles.Add(plane1)
1840: stepName = "profile3.Lines2d.AddBy2Points"
1841: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
1842: stepName = "profile3.Lines2d.AddBy2Points"
1843: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
1844: stepName = "profile3.Lines2d.AddBy2Points"
1845: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
1846: stepName = "profile3.Lines2d.AddBy2Points"
1847: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
1848: stepName = "profile3.Relations2d.AddKeypoint"
1849: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1850: stepName = "profile3.Relations2d.AddKeypoint"
1851: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1852: stepName = "profile3.Relations2d.AddKeypoint"
1853: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1854: stepName = "profile3.Relations2d.AddKeypoint"
1855: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1856: stepName = "profile3.Relations2d.AddFix"
1857: profile3.Relations2d.AddFix(line4)
1858: stepName = "profile3.Relations2d.AddFix"
1859: profile3.Relations2d.AddFix(line6)
1860: stepName = "profile3.Dimensions.Constraint"
1861: profile3.Dimensions.Constraint = False
1862: stepName = "profile3.Dimensions.AddLength"
1863: dimension8 = profile3.Dimensions.AddLength(line4)
1864: stepName = "profile3.Dimensions.AddLength"
1865: dimension9 = profile3.Dimensions.AddLength(line5)
1866: stepName = "profile3.End"
1867: validation10 = profile3.[End](12)
1868: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1869: stepName = "profile3.Visible"
1870: profile3.Visible = False
1871: stepName = "profile3.Lines2d.AddBy2Points"
1872: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
1873: stepName = "profile3.SetAxisOfRevolution"
1874: axis12 = profile3.SetAxisOfRevolution(axisline11)
1875: stepName = "helpers.BodyVolume"
1876: volume13 = BodyVolume(doc)
1877: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
1878: array4 = TypedArray("Profile", New Object() {profile3})
1879: model = doc.Models.AddFiniteRevolvedProtrusion(1, array4, axis12, 2, 4.71238898038469)
1880: stepName = "helpers.CheckFeature"
1881: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
1882: stepName = "model.RevolvedProtrusions.Item"
1883: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P03a"
1885: stepName = "helpers.BasePlane"
1886: plane1 = BasePlane(doc, "XY")
1887: stepName = "doc.ProfileSets.Add"
1888: ps2 = doc.ProfileSets.Add()
1889: stepName = "ps2.Profiles.Add"
1890: profile3 = ps2.Profiles.Add(plane1)
1891: stepName = "profile3.Lines2d.AddBy2Points"
1892: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1893: stepName = "profile3.Lines2d.AddBy2Points"
1894: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1895: stepName = "profile3.Lines2d.AddBy2Points"
1896: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1897: stepName = "profile3.Lines2d.AddBy2Points"
1898: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1899: stepName = "profile3.Relations2d.AddKeypoint"
1900: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1901: stepName = "profile3.Relations2d.AddKeypoint"
1902: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1903: stepName = "profile3.Relations2d.AddKeypoint"
1904: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1905: stepName = "profile3.Relations2d.AddKeypoint"
1906: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1907: stepName = "profile3.Relations2d.AddFix"
1908: profile3.Relations2d.AddFix(line4)
1909: stepName = "profile3.Relations2d.AddFix"
1910: profile3.Relations2d.AddFix(line6)
1911: stepName = "profile3.Dimensions.Constraint"
1912: profile3.Dimensions.Constraint = False
1913: stepName = "profile3.Dimensions.AddLength"
1914: dimension8 = profile3.Dimensions.AddLength(line4)
1915: stepName = "profile3.Dimensions.AddLength"
1916: dimension9 = profile3.Dimensions.AddLength(line5)
1917: stepName = "profile3.End"
1918: validation10 = profile3.[End](12)
1919: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1920: stepName = "profile3.Visible"
1921: profile3.Visible = False
1922: stepName = "helpers.BodyVolume"
1923: volume11 = BodyVolume(doc)
1924: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1925: array5 = TypedArray("Profile", New Object() {profile3})
1926: model = doc.Models.AddFiniteExtrudedProtrusion(1, array5, PlaneSide(plane1, 2, 2), 0.01)
1927: stepName = "helpers.CheckFeature"
1928: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1929: stepName = "model.ExtrudedProtrusions.Item"
1930: feature12 = model.ExtrudedProtrusions.Item(1)
1931: stepName = "helpers.FaceAt"
1932: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
1933: stepName = "doc.RefPlanes.AddParallelByDistance"
1934: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
1935: stepName = "doc.ProfileSets.Add"
1936: ps15 = doc.ProfileSets.Add()
1937: stepName = "ps15.Profiles.Add"
1938: profile16 = ps15.Profiles.Add(plane14)
1939: stepName = "profile16.Holes2d.Add"
1940: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
1941: stepName = "profile16.End"
1942: validation18 = profile16.[End](1)
1943: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
1944: stepName = "profile16.Visible"
1945: profile16.Visible = False
1946: stepName = "doc.HoleDataCollection.Add"
1947: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
1948: stepName = "helpers.BodyVolume"
1949: volume21 = BodyVolume(doc)
1950: stepName = "model.Holes.AddThroughAll"
1951: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
1952: stepName = "helpers.CheckFeature"
1953: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P03b"
1955: stepName = "helpers.BasePlane"
1956: plane1 = BasePlane(doc, "XY")
1957: stepName = "doc.ProfileSets.Add"
1958: ps2 = doc.ProfileSets.Add()
1959: stepName = "ps2.Profiles.Add"
1960: profile3 = ps2.Profiles.Add(plane1)
1961: stepName = "profile3.Lines2d.AddBy2Points"
1962: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1963: stepName = "profile3.Lines2d.AddBy2Points"
1964: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1965: stepName = "profile3.Lines2d.AddBy2Points"
1966: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1967: stepName = "profile3.Lines2d.AddBy2Points"
1968: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1969: stepName = "profile3.Relations2d.AddKeypoint"
1970: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1971: stepName = "profile3.Relations2d.AddKeypoint"
1972: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1973: stepName = "profile3.Relations2d.AddKeypoint"
1974: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1975: stepName = "profile3.Relations2d.AddKeypoint"
1976: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1977: stepName = "profile3.Relations2d.AddFix"
1978: profile3.Relations2d.AddFix(line4)
1979: stepName = "profile3.Relations2d.AddFix"
1980: profile3.Relations2d.AddFix(line6)
1981: stepName = "profile3.Dimensions.Constraint"
1982: profile3.Dimensions.Constraint = False
1983: stepName = "profile3.Dimensions.AddLength"
1984: dimension8 = profile3.Dimensions.AddLength(line4)
1985: stepName = "profile3.Dimensions.AddLength"
1986: dimension9 = profile3.Dimensions.AddLength(line5)
1987: stepName = "profile3.End"
1988: validation10 = profile3.[End](12)
1989: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1990: stepName = "profile3.Visible"
1991: profile3.Visible = False
1992: stepName = "helpers.BodyVolume"
1993: volume11 = BodyVolume(doc)
1994: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1995: array6 = TypedArray("Profile", New Object() {profile3})
1996: model = doc.Models.AddFiniteExtrudedProtrusion(1, array6, PlaneSide(plane1, 2, 2), 0.01)
1997: stepName = "helpers.CheckFeature"
1998: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1999: stepName = "model.ExtrudedProtrusions.Item"
2000: feature12 = model.ExtrudedProtrusions.Item(1)
2001: stepName = "helpers.FaceAt"
2002: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
2003: stepName = "doc.RefPlanes.AddParallelByDistance"
2004: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2005: stepName = "doc.ProfileSets.Add"
2006: ps15 = doc.ProfileSets.Add()
2007: stepName = "ps15.Profiles.Add"
2008: profile16 = ps15.Profiles.Add(plane14)
2009: stepName = "profile16.Holes2d.Add"
2010: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
2011: stepName = "profile16.End"
2012: validation18 = profile16.[End](1)
2013: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
2014: stepName = "profile16.Visible"
2015: profile16.Visible = False
2016: stepName = "doc.HoleDataCollection.Add"
2017: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igCounterboreHole"), 0.005, 0.009, 0.003, 0.0, 0.0, 0)
2018: stepName = "helpers.BodyVolume"
2019: volume21 = BodyVolume(doc)
2020: stepName = "model.Holes.AddThroughAll"
2021: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
2022: stepName = "helpers.CheckFeature"
2023: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P04a"
2025: stepName = "helpers.BasePlane"
2026: plane1 = BasePlane(doc, "XY")
2027: stepName = "doc.ProfileSets.Add"
2028: ps2 = doc.ProfileSets.Add()
2029: stepName = "ps2.Profiles.Add"
2030: profile3 = ps2.Profiles.Add(plane1)
2031: stepName = "profile3.Lines2d.AddBy2Points"
2032: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2033: stepName = "profile3.Lines2d.AddBy2Points"
2034: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2035: stepName = "profile3.Lines2d.AddBy2Points"
2036: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2037: stepName = "profile3.Lines2d.AddBy2Points"
2038: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2039: stepName = "profile3.Relations2d.AddKeypoint"
2040: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2041: stepName = "profile3.Relations2d.AddKeypoint"
2042: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2043: stepName = "profile3.Relations2d.AddKeypoint"
2044: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2045: stepName = "profile3.Relations2d.AddKeypoint"
2046: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2047: stepName = "profile3.Relations2d.AddFix"
2048: profile3.Relations2d.AddFix(line4)
2049: stepName = "profile3.Relations2d.AddFix"
2050: profile3.Relations2d.AddFix(line6)
2051: stepName = "profile3.Dimensions.Constraint"
2052: profile3.Dimensions.Constraint = False
2053: stepName = "profile3.Dimensions.AddLength"
2054: dimension8 = profile3.Dimensions.AddLength(line4)
2055: stepName = "profile3.Dimensions.AddLength"
2056: dimension9 = profile3.Dimensions.AddLength(line5)
2057: stepName = "profile3.End"
2058: validation10 = profile3.[End](12)
2059: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2060: stepName = "profile3.Visible"
2061: profile3.Visible = False
2062: stepName = "helpers.BodyVolume"
2063: volume11 = BodyVolume(doc)
2064: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2065: array7 = TypedArray("Profile", New Object() {profile3})
2066: model = doc.Models.AddFiniteExtrudedProtrusion(1, array7, PlaneSide(plane1, 2, 2), 0.01)
2067: stepName = "helpers.CheckFeature"
2068: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2069: stepName = "model.ExtrudedProtrusions.Item"
2070: feature12 = model.ExtrudedProtrusions.Item(1)
2071: stepName = "helpers.EdgeAt"
2072: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
2073: stepName = "helpers.BodyVolume"
2074: volume15 = BodyVolume(doc)
2075: stepName = "model.Rounds.Add"
2076: array8 = TypedArray("Edge", New Object() {edge13})
2077: array9 = TypedArray("Double", New Object() {0.002})
2078: round14 = model.Rounds.Add(1, array8, array9)
2079: stepName = "helpers.CheckFeature"
2080: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04b"
2082: stepName = "helpers.BasePlane"
2083: plane1 = BasePlane(doc, "XY")
2084: stepName = "doc.ProfileSets.Add"
2085: ps2 = doc.ProfileSets.Add()
2086: stepName = "ps2.Profiles.Add"
2087: profile3 = ps2.Profiles.Add(plane1)
2088: stepName = "profile3.Lines2d.AddBy2Points"
2089: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2090: stepName = "profile3.Lines2d.AddBy2Points"
2091: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2092: stepName = "profile3.Lines2d.AddBy2Points"
2093: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2094: stepName = "profile3.Lines2d.AddBy2Points"
2095: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2096: stepName = "profile3.Relations2d.AddKeypoint"
2097: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2098: stepName = "profile3.Relations2d.AddKeypoint"
2099: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2100: stepName = "profile3.Relations2d.AddKeypoint"
2101: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2102: stepName = "profile3.Relations2d.AddKeypoint"
2103: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2104: stepName = "profile3.Relations2d.AddFix"
2105: profile3.Relations2d.AddFix(line4)
2106: stepName = "profile3.Relations2d.AddFix"
2107: profile3.Relations2d.AddFix(line6)
2108: stepName = "profile3.Dimensions.Constraint"
2109: profile3.Dimensions.Constraint = False
2110: stepName = "profile3.Dimensions.AddLength"
2111: dimension8 = profile3.Dimensions.AddLength(line4)
2112: stepName = "profile3.Dimensions.AddLength"
2113: dimension9 = profile3.Dimensions.AddLength(line5)
2114: stepName = "profile3.End"
2115: validation10 = profile3.[End](12)
2116: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2117: stepName = "profile3.Visible"
2118: profile3.Visible = False
2119: stepName = "helpers.BodyVolume"
2120: volume11 = BodyVolume(doc)
2121: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2122: array10 = TypedArray("Profile", New Object() {profile3})
2123: model = doc.Models.AddFiniteExtrudedProtrusion(1, array10, PlaneSide(plane1, 2, 2), 0.01)
2124: stepName = "helpers.CheckFeature"
2125: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2126: stepName = "model.ExtrudedProtrusions.Item"
2127: feature12 = model.ExtrudedProtrusions.Item(1)
2128: stepName = "helpers.EdgeAt"
2129: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
2130: stepName = "helpers.BodyVolume"
2131: volume15 = BodyVolume(doc)
2132: stepName = "model.Rounds.Add"
2133: array11 = TypedArray("Edge", New Object() {edge13})
2134: array12 = TypedArray("Double", New Object() {0.003})
2135: round14 = model.Rounds.Add(1, array11, array12)
2136: stepName = "helpers.CheckFeature"
2137: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04c"
2139: stepName = "helpers.BasePlane"
2140: plane1 = BasePlane(doc, "XY")
2141: stepName = "doc.ProfileSets.Add"
2142: ps2 = doc.ProfileSets.Add()
2143: stepName = "ps2.Profiles.Add"
2144: profile3 = ps2.Profiles.Add(plane1)
2145: stepName = "profile3.Lines2d.AddBy2Points"
2146: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2147: stepName = "profile3.Lines2d.AddBy2Points"
2148: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2149: stepName = "profile3.Lines2d.AddBy2Points"
2150: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2151: stepName = "profile3.Lines2d.AddBy2Points"
2152: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2153: stepName = "profile3.Relations2d.AddKeypoint"
2154: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2155: stepName = "profile3.Relations2d.AddKeypoint"
2156: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2157: stepName = "profile3.Relations2d.AddKeypoint"
2158: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2159: stepName = "profile3.Relations2d.AddKeypoint"
2160: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2161: stepName = "profile3.Relations2d.AddFix"
2162: profile3.Relations2d.AddFix(line4)
2163: stepName = "profile3.Relations2d.AddFix"
2164: profile3.Relations2d.AddFix(line6)
2165: stepName = "profile3.Dimensions.Constraint"
2166: profile3.Dimensions.Constraint = False
2167: stepName = "profile3.Dimensions.AddLength"
2168: dimension8 = profile3.Dimensions.AddLength(line4)
2169: stepName = "profile3.Dimensions.AddLength"
2170: dimension9 = profile3.Dimensions.AddLength(line5)
2171: stepName = "profile3.End"
2172: validation10 = profile3.[End](12)
2173: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2174: stepName = "profile3.Visible"
2175: profile3.Visible = False
2176: stepName = "helpers.BodyVolume"
2177: volume11 = BodyVolume(doc)
2178: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2179: array13 = TypedArray("Profile", New Object() {profile3})
2180: model = doc.Models.AddFiniteExtrudedProtrusion(1, array13, PlaneSide(plane1, 2, 2), 0.01)
2181: stepName = "helpers.CheckFeature"
2182: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2183: stepName = "model.ExtrudedProtrusions.Item"
2184: feature12 = model.ExtrudedProtrusions.Item(1)
2185: stepName = "helpers.EdgeAt"
2186: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
2187: stepName = "helpers.EdgeAt"
2188: edge14 = EdgeAt(model, -0.01, 0.015, 0.005, 2)
2189: stepName = "helpers.BodyVolume"
2190: volume16 = BodyVolume(doc)
2191: stepName = "model.Rounds.Add"
2192: array14 = TypedArray("Edge", New Object() {edge13, edge14})
2193: array15 = TypedArray("Double", New Object() {0.002, 0.002})
2194: round15 = model.Rounds.Add(2, array14, array15)
2195: stepName = "helpers.CheckFeature"
2196: CheckFeature(doc, round15, volume16, "change", "model.Rounds.Add", False)
            Case "P04d"
2198: stepName = "helpers.BasePlane"
2199: plane1 = BasePlane(doc, "XY")
2200: stepName = "doc.ProfileSets.Add"
2201: ps2 = doc.ProfileSets.Add()
2202: stepName = "ps2.Profiles.Add"
2203: profile3 = ps2.Profiles.Add(plane1)
2204: stepName = "profile3.Lines2d.AddBy2Points"
2205: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2206: stepName = "profile3.Lines2d.AddBy2Points"
2207: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2208: stepName = "profile3.Lines2d.AddBy2Points"
2209: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2210: stepName = "profile3.Lines2d.AddBy2Points"
2211: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2212: stepName = "profile3.Relations2d.AddKeypoint"
2213: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2214: stepName = "profile3.Relations2d.AddKeypoint"
2215: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2216: stepName = "profile3.Relations2d.AddKeypoint"
2217: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2218: stepName = "profile3.Relations2d.AddKeypoint"
2219: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2220: stepName = "profile3.Relations2d.AddFix"
2221: profile3.Relations2d.AddFix(line4)
2222: stepName = "profile3.Relations2d.AddFix"
2223: profile3.Relations2d.AddFix(line6)
2224: stepName = "profile3.Dimensions.Constraint"
2225: profile3.Dimensions.Constraint = False
2226: stepName = "profile3.Dimensions.AddLength"
2227: dimension8 = profile3.Dimensions.AddLength(line4)
2228: stepName = "profile3.Dimensions.AddLength"
2229: dimension9 = profile3.Dimensions.AddLength(line5)
2230: stepName = "profile3.End"
2231: validation10 = profile3.[End](12)
2232: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2233: stepName = "profile3.Visible"
2234: profile3.Visible = False
2235: stepName = "helpers.BodyVolume"
2236: volume11 = BodyVolume(doc)
2237: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2238: array16 = TypedArray("Profile", New Object() {profile3})
2239: model = doc.Models.AddFiniteExtrudedProtrusion(1, array16, PlaneSide(plane1, 2, 2), 0.01)
2240: stepName = "helpers.CheckFeature"
2241: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2242: stepName = "model.ExtrudedProtrusions.Item"
2243: feature12 = model.ExtrudedProtrusions.Item(1)
2244: stepName = "helpers.EdgeAt"
2245: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
2246: stepName = "helpers.VertexAt"
2247: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
2248: stepName = "helpers.VertexAt"
2249: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
2250: stepName = "helpers.BodyVolume"
2251: volume17 = BodyVolume(doc)
2252: stepName = "model.Rounds.AddVariable"
2253: array17 = TypedArray("Edge", New Object() {edge13})
2254: array18 = TypedArray("Vertex", New Object() {vertex14, vertex15})
2255: array19 = TypedArray("Double", New Object() {0.001, 0.003})
2256: round16 = model.Rounds.AddVariable(1, array17, 2, array18, array19)
2257: stepName = "helpers.CheckFeature"
2258: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P04e"
2260: stepName = "helpers.BasePlane"
2261: plane1 = BasePlane(doc, "XY")
2262: stepName = "doc.ProfileSets.Add"
2263: ps2 = doc.ProfileSets.Add()
2264: stepName = "ps2.Profiles.Add"
2265: profile3 = ps2.Profiles.Add(plane1)
2266: stepName = "profile3.Lines2d.AddBy2Points"
2267: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2268: stepName = "profile3.Lines2d.AddBy2Points"
2269: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2270: stepName = "profile3.Lines2d.AddBy2Points"
2271: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2272: stepName = "profile3.Lines2d.AddBy2Points"
2273: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2274: stepName = "profile3.Relations2d.AddKeypoint"
2275: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2276: stepName = "profile3.Relations2d.AddKeypoint"
2277: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2278: stepName = "profile3.Relations2d.AddKeypoint"
2279: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2280: stepName = "profile3.Relations2d.AddKeypoint"
2281: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2282: stepName = "profile3.Relations2d.AddFix"
2283: profile3.Relations2d.AddFix(line4)
2284: stepName = "profile3.Relations2d.AddFix"
2285: profile3.Relations2d.AddFix(line6)
2286: stepName = "profile3.Dimensions.Constraint"
2287: profile3.Dimensions.Constraint = False
2288: stepName = "profile3.Dimensions.AddLength"
2289: dimension8 = profile3.Dimensions.AddLength(line4)
2290: stepName = "profile3.Dimensions.AddLength"
2291: dimension9 = profile3.Dimensions.AddLength(line5)
2292: stepName = "profile3.End"
2293: validation10 = profile3.[End](12)
2294: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2295: stepName = "profile3.Visible"
2296: profile3.Visible = False
2297: stepName = "helpers.BodyVolume"
2298: volume11 = BodyVolume(doc)
2299: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2300: array20 = TypedArray("Profile", New Object() {profile3})
2301: model = doc.Models.AddFiniteExtrudedProtrusion(1, array20, PlaneSide(plane1, 2, 2), 0.01)
2302: stepName = "helpers.CheckFeature"
2303: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2304: stepName = "model.ExtrudedProtrusions.Item"
2305: feature12 = model.ExtrudedProtrusions.Item(1)
2306: stepName = "helpers.EdgeAt"
2307: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
2308: stepName = "helpers.VertexAt"
2309: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
2310: stepName = "helpers.VertexAt"
2311: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
2312: stepName = "helpers.BodyVolume"
2313: volume17 = BodyVolume(doc)
2314: stepName = "model.Rounds.AddVariable"
2315: array21 = TypedArray("Edge", New Object() {edge13})
2316: array22 = TypedArray("Vertex", New Object() {vertex14, vertex15})
2317: array23 = TypedArray("Double", New Object() {0.003, 0.001})
2318: round16 = model.Rounds.AddVariable(1, array21, 2, array22, array23)
2319: stepName = "helpers.CheckFeature"
2320: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P05a"
2322: stepName = "helpers.BasePlane"
2323: plane1 = BasePlane(doc, "XY")
2324: stepName = "doc.ProfileSets.Add"
2325: ps2 = doc.ProfileSets.Add()
2326: stepName = "ps2.Profiles.Add"
2327: profile3 = ps2.Profiles.Add(plane1)
2328: stepName = "profile3.Lines2d.AddBy2Points"
2329: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2330: stepName = "profile3.Lines2d.AddBy2Points"
2331: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2332: stepName = "profile3.Lines2d.AddBy2Points"
2333: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2334: stepName = "profile3.Lines2d.AddBy2Points"
2335: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2336: stepName = "profile3.Relations2d.AddKeypoint"
2337: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2338: stepName = "profile3.Relations2d.AddKeypoint"
2339: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2340: stepName = "profile3.Relations2d.AddKeypoint"
2341: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2342: stepName = "profile3.Relations2d.AddKeypoint"
2343: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2344: stepName = "profile3.Relations2d.AddFix"
2345: profile3.Relations2d.AddFix(line4)
2346: stepName = "profile3.Relations2d.AddFix"
2347: profile3.Relations2d.AddFix(line6)
2348: stepName = "profile3.Dimensions.Constraint"
2349: profile3.Dimensions.Constraint = False
2350: stepName = "profile3.Dimensions.AddLength"
2351: dimension8 = profile3.Dimensions.AddLength(line4)
2352: stepName = "profile3.Dimensions.AddLength"
2353: dimension9 = profile3.Dimensions.AddLength(line5)
2354: stepName = "profile3.End"
2355: validation10 = profile3.[End](12)
2356: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2357: stepName = "profile3.Visible"
2358: profile3.Visible = False
2359: stepName = "helpers.BodyVolume"
2360: volume11 = BodyVolume(doc)
2361: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2362: array24 = TypedArray("Profile", New Object() {profile3})
2363: model = doc.Models.AddFiniteExtrudedProtrusion(1, array24, PlaneSide(plane1, 2, 2), 0.01)
2364: stepName = "helpers.CheckFeature"
2365: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2366: stepName = "model.ExtrudedProtrusions.Item"
2367: feature12 = model.ExtrudedProtrusions.Item(1)
2368: stepName = "helpers.EdgeAt"
2369: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
2370: stepName = "helpers.BodyVolume"
2371: volume15 = BodyVolume(doc)
2372: stepName = "model.Chamfers.AddEqualSetback"
2373: array25 = TypedArray("Edge", New Object() {edge13})
2374: chamfer14 = model.Chamfers.AddEqualSetback(1, array25, 0.001)
2375: stepName = "helpers.CheckFeature"
2376: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05b"
2378: stepName = "helpers.BasePlane"
2379: plane1 = BasePlane(doc, "XY")
2380: stepName = "doc.ProfileSets.Add"
2381: ps2 = doc.ProfileSets.Add()
2382: stepName = "ps2.Profiles.Add"
2383: profile3 = ps2.Profiles.Add(plane1)
2384: stepName = "profile3.Lines2d.AddBy2Points"
2385: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2386: stepName = "profile3.Lines2d.AddBy2Points"
2387: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2388: stepName = "profile3.Lines2d.AddBy2Points"
2389: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2390: stepName = "profile3.Lines2d.AddBy2Points"
2391: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2392: stepName = "profile3.Relations2d.AddKeypoint"
2393: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2394: stepName = "profile3.Relations2d.AddKeypoint"
2395: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2396: stepName = "profile3.Relations2d.AddKeypoint"
2397: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2398: stepName = "profile3.Relations2d.AddKeypoint"
2399: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2400: stepName = "profile3.Relations2d.AddFix"
2401: profile3.Relations2d.AddFix(line4)
2402: stepName = "profile3.Relations2d.AddFix"
2403: profile3.Relations2d.AddFix(line6)
2404: stepName = "profile3.Dimensions.Constraint"
2405: profile3.Dimensions.Constraint = False
2406: stepName = "profile3.Dimensions.AddLength"
2407: dimension8 = profile3.Dimensions.AddLength(line4)
2408: stepName = "profile3.Dimensions.AddLength"
2409: dimension9 = profile3.Dimensions.AddLength(line5)
2410: stepName = "profile3.End"
2411: validation10 = profile3.[End](12)
2412: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2413: stepName = "profile3.Visible"
2414: profile3.Visible = False
2415: stepName = "helpers.BodyVolume"
2416: volume11 = BodyVolume(doc)
2417: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2418: array26 = TypedArray("Profile", New Object() {profile3})
2419: model = doc.Models.AddFiniteExtrudedProtrusion(1, array26, PlaneSide(plane1, 2, 2), 0.01)
2420: stepName = "helpers.CheckFeature"
2421: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2422: stepName = "model.ExtrudedProtrusions.Item"
2423: feature12 = model.ExtrudedProtrusions.Item(1)
2424: stepName = "helpers.EdgeAt"
2425: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
2426: stepName = "helpers.BodyVolume"
2427: volume15 = BodyVolume(doc)
2428: stepName = "model.Chamfers.AddEqualSetback"
2429: array27 = TypedArray("Edge", New Object() {edge13})
2430: chamfer14 = model.Chamfers.AddEqualSetback(1, array27, 0.0015)
2431: stepName = "helpers.CheckFeature"
2432: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05c"
2434: stepName = "helpers.BasePlane"
2435: plane1 = BasePlane(doc, "XY")
2436: stepName = "doc.ProfileSets.Add"
2437: ps2 = doc.ProfileSets.Add()
2438: stepName = "ps2.Profiles.Add"
2439: profile3 = ps2.Profiles.Add(plane1)
2440: stepName = "profile3.Lines2d.AddBy2Points"
2441: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2442: stepName = "profile3.Lines2d.AddBy2Points"
2443: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2444: stepName = "profile3.Lines2d.AddBy2Points"
2445: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2446: stepName = "profile3.Lines2d.AddBy2Points"
2447: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2448: stepName = "profile3.Relations2d.AddKeypoint"
2449: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2450: stepName = "profile3.Relations2d.AddKeypoint"
2451: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2452: stepName = "profile3.Relations2d.AddKeypoint"
2453: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2454: stepName = "profile3.Relations2d.AddKeypoint"
2455: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2456: stepName = "profile3.Relations2d.AddFix"
2457: profile3.Relations2d.AddFix(line4)
2458: stepName = "profile3.Relations2d.AddFix"
2459: profile3.Relations2d.AddFix(line6)
2460: stepName = "profile3.Dimensions.Constraint"
2461: profile3.Dimensions.Constraint = False
2462: stepName = "profile3.Dimensions.AddLength"
2463: dimension8 = profile3.Dimensions.AddLength(line4)
2464: stepName = "profile3.Dimensions.AddLength"
2465: dimension9 = profile3.Dimensions.AddLength(line5)
2466: stepName = "profile3.End"
2467: validation10 = profile3.[End](12)
2468: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2469: stepName = "profile3.Visible"
2470: profile3.Visible = False
2471: stepName = "helpers.BodyVolume"
2472: volume11 = BodyVolume(doc)
2473: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2474: array28 = TypedArray("Profile", New Object() {profile3})
2475: model = doc.Models.AddFiniteExtrudedProtrusion(1, array28, PlaneSide(plane1, 2, 2), 0.01)
2476: stepName = "helpers.CheckFeature"
2477: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2478: stepName = "model.ExtrudedProtrusions.Item"
2479: feature12 = model.ExtrudedProtrusions.Item(1)
2480: stepName = "helpers.EdgeAt"
2481: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
2482: stepName = "helpers.ChamferFace"
2483: face14 = ChamferFace(model, edge13, False)
2484: stepName = "helpers.BodyVolume"
2485: volume16 = BodyVolume(doc)
2486: stepName = "model.Chamfers.AddUnequalSetback"
2487: array29 = TypedArray("Edge", New Object() {edge13})
2488: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array29, 0.001, 0.002)
2489: stepName = "helpers.CheckFeature"
2490: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05d"
2492: stepName = "helpers.BasePlane"
2493: plane1 = BasePlane(doc, "XY")
2494: stepName = "doc.ProfileSets.Add"
2495: ps2 = doc.ProfileSets.Add()
2496: stepName = "ps2.Profiles.Add"
2497: profile3 = ps2.Profiles.Add(plane1)
2498: stepName = "profile3.Lines2d.AddBy2Points"
2499: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2500: stepName = "profile3.Lines2d.AddBy2Points"
2501: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2502: stepName = "profile3.Lines2d.AddBy2Points"
2503: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2504: stepName = "profile3.Lines2d.AddBy2Points"
2505: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2506: stepName = "profile3.Relations2d.AddKeypoint"
2507: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2508: stepName = "profile3.Relations2d.AddKeypoint"
2509: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2510: stepName = "profile3.Relations2d.AddKeypoint"
2511: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2512: stepName = "profile3.Relations2d.AddKeypoint"
2513: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2514: stepName = "profile3.Relations2d.AddFix"
2515: profile3.Relations2d.AddFix(line4)
2516: stepName = "profile3.Relations2d.AddFix"
2517: profile3.Relations2d.AddFix(line6)
2518: stepName = "profile3.Dimensions.Constraint"
2519: profile3.Dimensions.Constraint = False
2520: stepName = "profile3.Dimensions.AddLength"
2521: dimension8 = profile3.Dimensions.AddLength(line4)
2522: stepName = "profile3.Dimensions.AddLength"
2523: dimension9 = profile3.Dimensions.AddLength(line5)
2524: stepName = "profile3.End"
2525: validation10 = profile3.[End](12)
2526: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2527: stepName = "profile3.Visible"
2528: profile3.Visible = False
2529: stepName = "helpers.BodyVolume"
2530: volume11 = BodyVolume(doc)
2531: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2532: array30 = TypedArray("Profile", New Object() {profile3})
2533: model = doc.Models.AddFiniteExtrudedProtrusion(1, array30, PlaneSide(plane1, 2, 2), 0.01)
2534: stepName = "helpers.CheckFeature"
2535: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2536: stepName = "model.ExtrudedProtrusions.Item"
2537: feature12 = model.ExtrudedProtrusions.Item(1)
2538: stepName = "helpers.EdgeAt"
2539: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
2540: stepName = "helpers.ChamferFace"
2541: face14 = ChamferFace(model, edge13, True)
2542: stepName = "helpers.BodyVolume"
2543: volume16 = BodyVolume(doc)
2544: stepName = "model.Chamfers.AddUnequalSetback"
2545: array31 = TypedArray("Edge", New Object() {edge13})
2546: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array31, 0.001, 0.002)
2547: stepName = "helpers.CheckFeature"
2548: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05e"
2550: stepName = "helpers.BasePlane"
2551: plane1 = BasePlane(doc, "XY")
2552: stepName = "doc.ProfileSets.Add"
2553: ps2 = doc.ProfileSets.Add()
2554: stepName = "ps2.Profiles.Add"
2555: profile3 = ps2.Profiles.Add(plane1)
2556: stepName = "profile3.Lines2d.AddBy2Points"
2557: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2558: stepName = "profile3.Lines2d.AddBy2Points"
2559: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2560: stepName = "profile3.Lines2d.AddBy2Points"
2561: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2562: stepName = "profile3.Lines2d.AddBy2Points"
2563: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2564: stepName = "profile3.Relations2d.AddKeypoint"
2565: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2566: stepName = "profile3.Relations2d.AddKeypoint"
2567: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2568: stepName = "profile3.Relations2d.AddKeypoint"
2569: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2570: stepName = "profile3.Relations2d.AddKeypoint"
2571: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2572: stepName = "profile3.Relations2d.AddFix"
2573: profile3.Relations2d.AddFix(line4)
2574: stepName = "profile3.Relations2d.AddFix"
2575: profile3.Relations2d.AddFix(line6)
2576: stepName = "profile3.Dimensions.Constraint"
2577: profile3.Dimensions.Constraint = False
2578: stepName = "profile3.Dimensions.AddLength"
2579: dimension8 = profile3.Dimensions.AddLength(line4)
2580: stepName = "profile3.Dimensions.AddLength"
2581: dimension9 = profile3.Dimensions.AddLength(line5)
2582: stepName = "profile3.End"
2583: validation10 = profile3.[End](12)
2584: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2585: stepName = "profile3.Visible"
2586: profile3.Visible = False
2587: stepName = "helpers.BodyVolume"
2588: volume11 = BodyVolume(doc)
2589: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2590: array32 = TypedArray("Profile", New Object() {profile3})
2591: model = doc.Models.AddFiniteExtrudedProtrusion(1, array32, PlaneSide(plane1, 2, 2), 0.01)
2592: stepName = "helpers.CheckFeature"
2593: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2594: stepName = "model.ExtrudedProtrusions.Item"
2595: feature12 = model.ExtrudedProtrusions.Item(1)
2596: stepName = "helpers.EdgeAt"
2597: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
2598: stepName = "helpers.FaceAt"
2599: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
2600: stepName = "helpers.BodyVolume"
2601: volume16 = BodyVolume(doc)
2602: stepName = "model.Chamfers.AddSetbackAngle"
2603: array33 = TypedArray("Edge", New Object() {edge13})
2604: chamfer15 = model.Chamfers.AddSetbackAngle(face14, 1, array33, 0.002, 0.5235987755982988)
2605: stepName = "helpers.CheckFeature"
2606: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P05f"
2608: stepName = "helpers.BasePlane"
2609: plane1 = BasePlane(doc, "XY")
2610: stepName = "doc.ProfileSets.Add"
2611: ps2 = doc.ProfileSets.Add()
2612: stepName = "ps2.Profiles.Add"
2613: profile3 = ps2.Profiles.Add(plane1)
2614: stepName = "profile3.Lines2d.AddBy2Points"
2615: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2616: stepName = "profile3.Lines2d.AddBy2Points"
2617: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2618: stepName = "profile3.Lines2d.AddBy2Points"
2619: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2620: stepName = "profile3.Lines2d.AddBy2Points"
2621: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2622: stepName = "profile3.Relations2d.AddKeypoint"
2623: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2624: stepName = "profile3.Relations2d.AddKeypoint"
2625: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2626: stepName = "profile3.Relations2d.AddKeypoint"
2627: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2628: stepName = "profile3.Relations2d.AddKeypoint"
2629: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2630: stepName = "profile3.Relations2d.AddFix"
2631: profile3.Relations2d.AddFix(line4)
2632: stepName = "profile3.Relations2d.AddFix"
2633: profile3.Relations2d.AddFix(line6)
2634: stepName = "profile3.Dimensions.Constraint"
2635: profile3.Dimensions.Constraint = False
2636: stepName = "profile3.Dimensions.AddLength"
2637: dimension8 = profile3.Dimensions.AddLength(line4)
2638: stepName = "profile3.Dimensions.AddLength"
2639: dimension9 = profile3.Dimensions.AddLength(line5)
2640: stepName = "profile3.End"
2641: validation10 = profile3.[End](12)
2642: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2643: stepName = "profile3.Visible"
2644: profile3.Visible = False
2645: stepName = "helpers.BodyVolume"
2646: volume11 = BodyVolume(doc)
2647: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2648: array34 = TypedArray("Profile", New Object() {profile3})
2649: model = doc.Models.AddFiniteExtrudedProtrusion(1, array34, PlaneSide(plane1, 2, 2), 0.01)
2650: stepName = "helpers.CheckFeature"
2651: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2652: stepName = "model.ExtrudedProtrusions.Item"
2653: feature12 = model.ExtrudedProtrusions.Item(1)
2654: stepName = "helpers.EdgeAt"
2655: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
2656: stepName = "helpers.FaceAt"
2657: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
2658: stepName = "helpers.OtherFace"
2659: face15 = OtherFace(model, edge13, face14)
2660: stepName = "helpers.BodyVolume"
2661: volume17 = BodyVolume(doc)
2662: stepName = "model.Chamfers.AddSetbackAngle"
2663: array35 = TypedArray("Edge", New Object() {edge13})
2664: chamfer16 = model.Chamfers.AddSetbackAngle(face15, 1, array35, 0.002, 0.5235987755982988)
2665: stepName = "helpers.CheckFeature"
2666: CheckFeature(doc, chamfer16, volume17, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P06a"
2668: stepName = "helpers.BasePlane"
2669: plane1 = BasePlane(doc, "XY")
2670: stepName = "doc.ProfileSets.Add"
2671: ps2 = doc.ProfileSets.Add()
2672: stepName = "ps2.Profiles.Add"
2673: profile3 = ps2.Profiles.Add(plane1)
2674: stepName = "profile3.Lines2d.AddBy2Points"
2675: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2676: stepName = "profile3.Lines2d.AddBy2Points"
2677: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2678: stepName = "profile3.Lines2d.AddBy2Points"
2679: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2680: stepName = "profile3.Lines2d.AddBy2Points"
2681: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2682: stepName = "profile3.Relations2d.AddKeypoint"
2683: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2684: stepName = "profile3.Relations2d.AddKeypoint"
2685: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2686: stepName = "profile3.Relations2d.AddKeypoint"
2687: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2688: stepName = "profile3.Relations2d.AddKeypoint"
2689: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2690: stepName = "profile3.Relations2d.AddFix"
2691: profile3.Relations2d.AddFix(line4)
2692: stepName = "profile3.Relations2d.AddFix"
2693: profile3.Relations2d.AddFix(line6)
2694: stepName = "profile3.Dimensions.Constraint"
2695: profile3.Dimensions.Constraint = False
2696: stepName = "profile3.Dimensions.AddLength"
2697: dimension8 = profile3.Dimensions.AddLength(line4)
2698: stepName = "profile3.Dimensions.AddLength"
2699: dimension9 = profile3.Dimensions.AddLength(line5)
2700: stepName = "profile3.End"
2701: validation10 = profile3.[End](12)
2702: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2703: stepName = "profile3.Visible"
2704: profile3.Visible = False
2705: stepName = "helpers.BodyVolume"
2706: volume11 = BodyVolume(doc)
2707: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2708: array36 = TypedArray("Profile", New Object() {profile3})
2709: model = doc.Models.AddFiniteExtrudedProtrusion(1, array36, PlaneSide(plane1, 2, 2), 0.01)
2710: stepName = "helpers.CheckFeature"
2711: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2712: stepName = "model.ExtrudedProtrusions.Item"
2713: feature12 = model.ExtrudedProtrusions.Item(1)
2714: stepName = "helpers.FaceAt"
2715: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
2716: stepName = "helpers.BodyVolume"
2717: volume15 = BodyVolume(doc)
2718: stepName = "model.Thinwalls.Add"
2719: array37 = TypedArray("Face", New Object() {face14})
2720: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.0015, array37)
2721: stepName = "helpers.CheckFeature"
2722: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P06b"
2724: stepName = "helpers.BasePlane"
2725: plane1 = BasePlane(doc, "XY")
2726: stepName = "doc.ProfileSets.Add"
2727: ps2 = doc.ProfileSets.Add()
2728: stepName = "ps2.Profiles.Add"
2729: profile3 = ps2.Profiles.Add(plane1)
2730: stepName = "profile3.Lines2d.AddBy2Points"
2731: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2732: stepName = "profile3.Lines2d.AddBy2Points"
2733: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2734: stepName = "profile3.Lines2d.AddBy2Points"
2735: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2736: stepName = "profile3.Lines2d.AddBy2Points"
2737: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2738: stepName = "profile3.Relations2d.AddKeypoint"
2739: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2740: stepName = "profile3.Relations2d.AddKeypoint"
2741: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2742: stepName = "profile3.Relations2d.AddKeypoint"
2743: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2744: stepName = "profile3.Relations2d.AddKeypoint"
2745: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2746: stepName = "profile3.Relations2d.AddFix"
2747: profile3.Relations2d.AddFix(line4)
2748: stepName = "profile3.Relations2d.AddFix"
2749: profile3.Relations2d.AddFix(line6)
2750: stepName = "profile3.Dimensions.Constraint"
2751: profile3.Dimensions.Constraint = False
2752: stepName = "profile3.Dimensions.AddLength"
2753: dimension8 = profile3.Dimensions.AddLength(line4)
2754: stepName = "profile3.Dimensions.AddLength"
2755: dimension9 = profile3.Dimensions.AddLength(line5)
2756: stepName = "profile3.End"
2757: validation10 = profile3.[End](12)
2758: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2759: stepName = "profile3.Visible"
2760: profile3.Visible = False
2761: stepName = "helpers.BodyVolume"
2762: volume11 = BodyVolume(doc)
2763: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2764: array38 = TypedArray("Profile", New Object() {profile3})
2765: model = doc.Models.AddFiniteExtrudedProtrusion(1, array38, PlaneSide(plane1, 2, 2), 0.01)
2766: stepName = "helpers.CheckFeature"
2767: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2768: stepName = "model.ExtrudedProtrusions.Item"
2769: feature12 = model.ExtrudedProtrusions.Item(1)
2770: stepName = "helpers.FaceAt"
2771: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
2772: stepName = "helpers.BodyVolume"
2773: volume15 = BodyVolume(doc)
2774: stepName = "model.Thinwalls.Add"
2775: array39 = TypedArray("Face", New Object() {face14})
2776: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.002, array39)
2777: stepName = "helpers.CheckFeature"
2778: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P07a"
2780: stepName = "helpers.BasePlane"
2781: plane1 = BasePlane(doc, "XY")
2782: stepName = "doc.ProfileSets.Add"
2783: ps2 = doc.ProfileSets.Add()
2784: stepName = "ps2.Profiles.Add"
2785: profile3 = ps2.Profiles.Add(plane1)
2786: stepName = "profile3.Lines2d.AddBy2Points"
2787: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
2788: stepName = "profile3.Lines2d.AddBy2Points"
2789: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
2790: stepName = "profile3.Lines2d.AddBy2Points"
2791: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
2792: stepName = "profile3.Lines2d.AddBy2Points"
2793: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
2794: stepName = "profile3.Relations2d.AddKeypoint"
2795: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2796: stepName = "profile3.Relations2d.AddKeypoint"
2797: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2798: stepName = "profile3.Relations2d.AddKeypoint"
2799: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2800: stepName = "profile3.Relations2d.AddKeypoint"
2801: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2802: stepName = "profile3.Relations2d.AddFix"
2803: profile3.Relations2d.AddFix(line4)
2804: stepName = "profile3.Relations2d.AddFix"
2805: profile3.Relations2d.AddFix(line6)
2806: stepName = "profile3.Dimensions.Constraint"
2807: profile3.Dimensions.Constraint = False
2808: stepName = "profile3.Dimensions.AddLength"
2809: dimension8 = profile3.Dimensions.AddLength(line4)
2810: stepName = "profile3.Dimensions.AddLength"
2811: dimension9 = profile3.Dimensions.AddLength(line5)
2812: stepName = "profile3.End"
2813: validation10 = profile3.[End](12)
2814: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2815: stepName = "profile3.Visible"
2816: profile3.Visible = False
2817: stepName = "helpers.BodyVolume"
2818: volume11 = BodyVolume(doc)
2819: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2820: array40 = TypedArray("Profile", New Object() {profile3})
2821: model = doc.Models.AddFiniteExtrudedProtrusion(1, array40, PlaneSide(plane1, 2, 2), 0.005)
2822: stepName = "helpers.CheckFeature"
2823: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2824: stepName = "model.ExtrudedProtrusions.Item"
2825: feature12 = model.ExtrudedProtrusions.Item(1)
2826: stepName = "helpers.FaceAt"
2827: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
2828: stepName = "doc.RefPlanes.AddParallelByDistance"
2829: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2830: stepName = "doc.ProfileSets.Add"
2831: ps15 = doc.ProfileSets.Add()
2832: stepName = "ps15.Profiles.Add"
2833: profile16 = ps15.Profiles.Add(plane14)
2834: stepName = "profile16.Holes2d.Add"
2835: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
2836: stepName = "profile16.End"
2837: validation18 = profile16.[End](1)
2838: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
2839: stepName = "profile16.Visible"
2840: profile16.Visible = False
2841: stepName = "doc.HoleDataCollection.Add"
2842: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
2843: stepName = "helpers.BodyVolume"
2844: volume21 = BodyVolume(doc)
2845: stepName = "model.Holes.AddThroughAll"
2846: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
2847: stepName = "helpers.CheckFeature"
2848: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
2849: stepName = "helpers.BasePlane"
2850: plane22 = BasePlane(doc, "XY")
2851: stepName = "helpers.BodyVolume"
2852: volume24 = BodyVolume(doc)
2853: stepName = "model.Patterns.AddByRectangular"
2854: array41 = TypedArray("Hole", New Object() {hole20})
2855: pattern23 = model.Patterns.AddByRectangular(1, array41, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
2856: stepName = "helpers.CheckFeature"
2857: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P07b"
2859: stepName = "helpers.BasePlane"
2860: plane1 = BasePlane(doc, "XY")
2861: stepName = "doc.ProfileSets.Add"
2862: ps2 = doc.ProfileSets.Add()
2863: stepName = "ps2.Profiles.Add"
2864: profile3 = ps2.Profiles.Add(plane1)
2865: stepName = "profile3.Lines2d.AddBy2Points"
2866: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
2867: stepName = "profile3.Lines2d.AddBy2Points"
2868: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
2869: stepName = "profile3.Lines2d.AddBy2Points"
2870: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
2871: stepName = "profile3.Lines2d.AddBy2Points"
2872: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
2873: stepName = "profile3.Relations2d.AddKeypoint"
2874: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2875: stepName = "profile3.Relations2d.AddKeypoint"
2876: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2877: stepName = "profile3.Relations2d.AddKeypoint"
2878: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2879: stepName = "profile3.Relations2d.AddKeypoint"
2880: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2881: stepName = "profile3.Relations2d.AddFix"
2882: profile3.Relations2d.AddFix(line4)
2883: stepName = "profile3.Relations2d.AddFix"
2884: profile3.Relations2d.AddFix(line6)
2885: stepName = "profile3.Dimensions.Constraint"
2886: profile3.Dimensions.Constraint = False
2887: stepName = "profile3.Dimensions.AddLength"
2888: dimension8 = profile3.Dimensions.AddLength(line4)
2889: stepName = "profile3.Dimensions.AddLength"
2890: dimension9 = profile3.Dimensions.AddLength(line5)
2891: stepName = "profile3.End"
2892: validation10 = profile3.[End](12)
2893: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2894: stepName = "profile3.Visible"
2895: profile3.Visible = False
2896: stepName = "helpers.BodyVolume"
2897: volume11 = BodyVolume(doc)
2898: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2899: array42 = TypedArray("Profile", New Object() {profile3})
2900: model = doc.Models.AddFiniteExtrudedProtrusion(1, array42, PlaneSide(plane1, 2, 2), 0.005)
2901: stepName = "helpers.CheckFeature"
2902: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2903: stepName = "model.ExtrudedProtrusions.Item"
2904: feature12 = model.ExtrudedProtrusions.Item(1)
2905: stepName = "helpers.FaceAt"
2906: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
2907: stepName = "doc.RefPlanes.AddParallelByDistance"
2908: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2909: stepName = "doc.ProfileSets.Add"
2910: ps15 = doc.ProfileSets.Add()
2911: stepName = "ps15.Profiles.Add"
2912: profile16 = ps15.Profiles.Add(plane14)
2913: stepName = "profile16.Holes2d.Add"
2914: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
2915: stepName = "profile16.End"
2916: validation18 = profile16.[End](1)
2917: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
2918: stepName = "profile16.Visible"
2919: profile16.Visible = False
2920: stepName = "doc.HoleDataCollection.Add"
2921: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
2922: stepName = "helpers.BodyVolume"
2923: volume21 = BodyVolume(doc)
2924: stepName = "model.Holes.AddThroughAll"
2925: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
2926: stepName = "helpers.CheckFeature"
2927: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
2928: stepName = "helpers.BasePlane"
2929: plane22 = BasePlane(doc, "XY")
2930: stepName = "helpers.BodyVolume"
2931: volume24 = BodyVolume(doc)
2932: stepName = "model.Patterns.AddByRectangular"
2933: array43 = TypedArray("Hole", New Object() {hole20})
2934: pattern23 = model.Patterns.AddByRectangular(1, array43, plane22, 4, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
2935: stepName = "helpers.CheckFeature"
2936: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P08a"
2938: stepName = "helpers.BasePlane"
2939: plane1 = BasePlane(doc, "XY")
2940: stepName = "doc.ProfileSets.Add"
2941: ps2 = doc.ProfileSets.Add()
2942: stepName = "ps2.Profiles.Add"
2943: profile3 = ps2.Profiles.Add(plane1)
2944: stepName = "profile3.Circles2d.AddByCenterRadius"
2945: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
2946: stepName = "profile3.Relations2d.AddFix"
2947: profile3.Relations2d.AddFix(circle4)
2948: stepName = "profile3.Dimensions.Constraint"
2949: profile3.Dimensions.Constraint = False
2950: stepName = "profile3.Dimensions.AddCircularDiameter"
2951: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
2952: stepName = "profile3.End"
2953: validation6 = profile3.[End](12)
2954: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
2955: stepName = "profile3.Visible"
2956: profile3.Visible = False
2957: stepName = "helpers.BodyVolume"
2958: volume7 = BodyVolume(doc)
2959: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2960: array44 = TypedArray("Profile", New Object() {profile3})
2961: model = doc.Models.AddFiniteExtrudedProtrusion(1, array44, PlaneSide(plane1, 2, 2), 0.005)
2962: stepName = "helpers.CheckFeature"
2963: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2964: stepName = "model.ExtrudedProtrusions.Item"
2965: feature8 = model.ExtrudedProtrusions.Item(1)
2966: stepName = "helpers.FaceAt"
2967: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
2968: stepName = "doc.RefPlanes.AddParallelByDistance"
2969: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2970: stepName = "doc.ProfileSets.Add"
2971: ps11 = doc.ProfileSets.Add()
2972: stepName = "ps11.Profiles.Add"
2973: profile12 = ps11.Profiles.Add(plane10)
2974: stepName = "profile12.Holes2d.Add"
2975: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
2976: stepName = "profile12.End"
2977: validation14 = profile12.[End](1)
2978: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
2979: stepName = "profile12.Visible"
2980: profile12.Visible = False
2981: stepName = "doc.HoleDataCollection.Add"
2982: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
2983: stepName = "helpers.BodyVolume"
2984: volume17 = BodyVolume(doc)
2985: stepName = "model.Holes.AddThroughAll"
2986: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
2987: stepName = "helpers.CheckFeature"
2988: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
2989: stepName = "helpers.BasePlane"
2990: plane18 = BasePlane(doc, "XY")
2991: stepName = "helpers.BodyVolume"
2992: volume20 = BodyVolume(doc)
2993: stepName = "model.Patterns.AddByCircular"
2994: array45 = TypedArray("Hole", New Object() {hole16})
2995: array46 = TypedArray("Double", New Object() {0, 0, 0})
2996: pattern19 = model.Patterns.AddByCircular(1, array45, plane18, 6, 1.0471975511965976, array46, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
2997: stepName = "helpers.CheckFeature"
2998: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P08b"
3000: stepName = "helpers.BasePlane"
3001: plane1 = BasePlane(doc, "XY")
3002: stepName = "doc.ProfileSets.Add"
3003: ps2 = doc.ProfileSets.Add()
3004: stepName = "ps2.Profiles.Add"
3005: profile3 = ps2.Profiles.Add(plane1)
3006: stepName = "profile3.Circles2d.AddByCenterRadius"
3007: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
3008: stepName = "profile3.Relations2d.AddFix"
3009: profile3.Relations2d.AddFix(circle4)
3010: stepName = "profile3.Dimensions.Constraint"
3011: profile3.Dimensions.Constraint = False
3012: stepName = "profile3.Dimensions.AddCircularDiameter"
3013: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
3014: stepName = "profile3.End"
3015: validation6 = profile3.[End](12)
3016: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
3017: stepName = "profile3.Visible"
3018: profile3.Visible = False
3019: stepName = "helpers.BodyVolume"
3020: volume7 = BodyVolume(doc)
3021: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3022: array47 = TypedArray("Profile", New Object() {profile3})
3023: model = doc.Models.AddFiniteExtrudedProtrusion(1, array47, PlaneSide(plane1, 2, 2), 0.005)
3024: stepName = "helpers.CheckFeature"
3025: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3026: stepName = "model.ExtrudedProtrusions.Item"
3027: feature8 = model.ExtrudedProtrusions.Item(1)
3028: stepName = "helpers.FaceAt"
3029: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
3030: stepName = "doc.RefPlanes.AddParallelByDistance"
3031: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3032: stepName = "doc.ProfileSets.Add"
3033: ps11 = doc.ProfileSets.Add()
3034: stepName = "ps11.Profiles.Add"
3035: profile12 = ps11.Profiles.Add(plane10)
3036: stepName = "profile12.Holes2d.Add"
3037: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
3038: stepName = "profile12.End"
3039: validation14 = profile12.[End](1)
3040: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
3041: stepName = "profile12.Visible"
3042: profile12.Visible = False
3043: stepName = "doc.HoleDataCollection.Add"
3044: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
3045: stepName = "helpers.BodyVolume"
3046: volume17 = BodyVolume(doc)
3047: stepName = "model.Holes.AddThroughAll"
3048: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
3049: stepName = "helpers.CheckFeature"
3050: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
3051: stepName = "helpers.BasePlane"
3052: plane18 = BasePlane(doc, "XY")
3053: stepName = "helpers.BodyVolume"
3054: volume20 = BodyVolume(doc)
3055: stepName = "model.Patterns.AddByCircular"
3056: array48 = TypedArray("Hole", New Object() {hole16})
3057: array49 = TypedArray("Double", New Object() {0, 0, 0})
3058: pattern19 = model.Patterns.AddByCircular(1, array48, plane18, 8, 0.7853981633974483, array49, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
3059: stepName = "helpers.CheckFeature"
3060: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P09a"
3062: stepName = "helpers.BasePlane"
3063: plane1 = BasePlane(doc, "XY")
3064: stepName = "doc.ProfileSets.Add"
3065: ps2 = doc.ProfileSets.Add()
3066: stepName = "ps2.Profiles.Add"
3067: profile3 = ps2.Profiles.Add(plane1)
3068: stepName = "profile3.Lines2d.AddBy2Points"
3069: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3070: stepName = "profile3.Lines2d.AddBy2Points"
3071: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3072: stepName = "profile3.Lines2d.AddBy2Points"
3073: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3074: stepName = "profile3.Lines2d.AddBy2Points"
3075: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3076: stepName = "profile3.Relations2d.AddKeypoint"
3077: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3078: stepName = "profile3.Relations2d.AddKeypoint"
3079: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3080: stepName = "profile3.Relations2d.AddKeypoint"
3081: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3082: stepName = "profile3.Relations2d.AddKeypoint"
3083: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3084: stepName = "profile3.Relations2d.AddFix"
3085: profile3.Relations2d.AddFix(line4)
3086: stepName = "profile3.Relations2d.AddFix"
3087: profile3.Relations2d.AddFix(line6)
3088: stepName = "profile3.Dimensions.Constraint"
3089: profile3.Dimensions.Constraint = False
3090: stepName = "profile3.Dimensions.AddLength"
3091: dimension8 = profile3.Dimensions.AddLength(line4)
3092: stepName = "profile3.Dimensions.AddLength"
3093: dimension9 = profile3.Dimensions.AddLength(line5)
3094: stepName = "profile3.End"
3095: validation10 = profile3.[End](12)
3096: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3097: stepName = "profile3.Visible"
3098: profile3.Visible = False
3099: stepName = "helpers.BodyVolume"
3100: volume11 = BodyVolume(doc)
3101: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3102: array50 = TypedArray("Profile", New Object() {profile3})
3103: model = doc.Models.AddFiniteExtrudedProtrusion(1, array50, PlaneSide(plane1, 2, 2), 0.01)
3104: stepName = "helpers.CheckFeature"
3105: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3106: stepName = "model.ExtrudedProtrusions.Item"
3107: feature12 = model.ExtrudedProtrusions.Item(1)
3108: stepName = "helpers.FaceAt"
3109: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
3110: stepName = "doc.RefPlanes.AddParallelByDistance"
3111: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3112: stepName = "doc.ProfileSets.Add"
3113: ps15 = doc.ProfileSets.Add()
3114: stepName = "ps15.Profiles.Add"
3115: profile16 = ps15.Profiles.Add(plane14)
3116: stepName = "profile16.Lines2d.AddBy2Points"
3117: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
3118: stepName = "profile16.Lines2d.AddBy2Points"
3119: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
3120: stepName = "profile16.Lines2d.AddBy2Points"
3121: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
3122: stepName = "profile16.Lines2d.AddBy2Points"
3123: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
3124: stepName = "profile16.Relations2d.AddKeypoint"
3125: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
3126: stepName = "profile16.Relations2d.AddKeypoint"
3127: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
3128: stepName = "profile16.Relations2d.AddKeypoint"
3129: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
3130: stepName = "profile16.Relations2d.AddKeypoint"
3131: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
3132: stepName = "profile16.Relations2d.AddFix"
3133: profile16.Relations2d.AddFix(line17)
3134: stepName = "profile16.Relations2d.AddFix"
3135: profile16.Relations2d.AddFix(line19)
3136: stepName = "profile16.Dimensions.Constraint"
3137: profile16.Dimensions.Constraint = False
3138: stepName = "profile16.Dimensions.AddLength"
3139: dimension21 = profile16.Dimensions.AddLength(line17)
3140: stepName = "profile16.Dimensions.AddLength"
3141: dimension22 = profile16.Dimensions.AddLength(line18)
3142: stepName = "profile16.End"
3143: validation23 = profile16.[End](1)
3144: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
3145: stepName = "profile16.Visible"
3146: profile16.Visible = False
3147: stepName = "helpers.BodyVolume"
3148: volume25 = BodyVolume(doc)
3149: stepName = "model.ExtrudedProtrusions.AddFinite"
3150: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
3151: stepName = "helpers.CheckFeature"
3152: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
3153: stepName = "helpers.BasePlane"
3154: plane26 = BasePlane(doc, "XZ")
3155: stepName = "helpers.BodyVolume"
3156: volume28 = BodyVolume(doc)
3157: stepName = "model.MirrorCopies.Add"
3158: array51 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
3159: mirror27 = model.MirrorCopies.Add(plane26, 1, array51)
3160: stepName = "helpers.CheckFeature"
3161: CheckFeature(doc, mirror27, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P09b"
3163: stepName = "helpers.BasePlane"
3164: plane1 = BasePlane(doc, "XY")
3165: stepName = "doc.ProfileSets.Add"
3166: ps2 = doc.ProfileSets.Add()
3167: stepName = "ps2.Profiles.Add"
3168: profile3 = ps2.Profiles.Add(plane1)
3169: stepName = "profile3.Lines2d.AddBy2Points"
3170: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3171: stepName = "profile3.Lines2d.AddBy2Points"
3172: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3173: stepName = "profile3.Lines2d.AddBy2Points"
3174: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3175: stepName = "profile3.Lines2d.AddBy2Points"
3176: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3177: stepName = "profile3.Relations2d.AddKeypoint"
3178: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3179: stepName = "profile3.Relations2d.AddKeypoint"
3180: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3181: stepName = "profile3.Relations2d.AddKeypoint"
3182: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3183: stepName = "profile3.Relations2d.AddKeypoint"
3184: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3185: stepName = "profile3.Relations2d.AddFix"
3186: profile3.Relations2d.AddFix(line4)
3187: stepName = "profile3.Relations2d.AddFix"
3188: profile3.Relations2d.AddFix(line6)
3189: stepName = "profile3.Dimensions.Constraint"
3190: profile3.Dimensions.Constraint = False
3191: stepName = "profile3.Dimensions.AddLength"
3192: dimension8 = profile3.Dimensions.AddLength(line4)
3193: stepName = "profile3.Dimensions.AddLength"
3194: dimension9 = profile3.Dimensions.AddLength(line5)
3195: stepName = "profile3.End"
3196: validation10 = profile3.[End](12)
3197: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3198: stepName = "profile3.Visible"
3199: profile3.Visible = False
3200: stepName = "helpers.BodyVolume"
3201: volume11 = BodyVolume(doc)
3202: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3203: array52 = TypedArray("Profile", New Object() {profile3})
3204: model = doc.Models.AddFiniteExtrudedProtrusion(1, array52, PlaneSide(plane1, 2, 2), 0.01)
3205: stepName = "helpers.CheckFeature"
3206: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3207: stepName = "model.ExtrudedProtrusions.Item"
3208: feature12 = model.ExtrudedProtrusions.Item(1)
3209: stepName = "helpers.FaceAt"
3210: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
3211: stepName = "doc.RefPlanes.AddParallelByDistance"
3212: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3213: stepName = "doc.ProfileSets.Add"
3214: ps15 = doc.ProfileSets.Add()
3215: stepName = "ps15.Profiles.Add"
3216: profile16 = ps15.Profiles.Add(plane14)
3217: stepName = "profile16.Lines2d.AddBy2Points"
3218: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1))
3219: stepName = "profile16.Lines2d.AddBy2Points"
3220: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1))
3221: stepName = "profile16.Lines2d.AddBy2Points"
3222: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1))
3223: stepName = "profile16.Lines2d.AddBy2Points"
3224: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1))
3225: stepName = "profile16.Relations2d.AddKeypoint"
3226: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
3227: stepName = "profile16.Relations2d.AddKeypoint"
3228: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
3229: stepName = "profile16.Relations2d.AddKeypoint"
3230: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
3231: stepName = "profile16.Relations2d.AddKeypoint"
3232: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
3233: stepName = "profile16.Relations2d.AddFix"
3234: profile16.Relations2d.AddFix(line17)
3235: stepName = "profile16.Relations2d.AddFix"
3236: profile16.Relations2d.AddFix(line19)
3237: stepName = "profile16.Dimensions.Constraint"
3238: profile16.Dimensions.Constraint = False
3239: stepName = "profile16.Dimensions.AddLength"
3240: dimension21 = profile16.Dimensions.AddLength(line17)
3241: stepName = "profile16.Dimensions.AddLength"
3242: dimension22 = profile16.Dimensions.AddLength(line18)
3243: stepName = "profile16.End"
3244: validation23 = profile16.[End](1)
3245: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
3246: stepName = "profile16.Visible"
3247: profile16.Visible = False
3248: stepName = "helpers.BodyVolume"
3249: volume25 = BodyVolume(doc)
3250: stepName = "model.ExtrudedProtrusions.AddFinite"
3251: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
3252: stepName = "helpers.CheckFeature"
3253: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
3254: stepName = "helpers.BasePlane"
3255: plane26 = BasePlane(doc, "XZ")
3256: stepName = "helpers.BodyVolume"
3257: volume28 = BodyVolume(doc)
3258: stepName = "model.MirrorCopies.Add"
3259: array53 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
3260: mirror27 = model.MirrorCopies.Add(plane26, 1, array53)
3261: stepName = "helpers.CheckFeature"
3262: CheckFeature(doc, mirror27, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P10a"
3264: stepName = "helpers.BasePlane"
3265: plane1 = BasePlane(doc, "XY")
3266: stepName = "doc.ProfileSets.Add"
3267: ps2 = doc.ProfileSets.Add()
3268: stepName = "ps2.Profiles.Add"
3269: profile3 = ps2.Profiles.Add(plane1)
3270: stepName = "profile3.Lines2d.AddBy2Points"
3271: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
3272: stepName = "profile3.Dimensions.Constraint"
3273: profile3.Dimensions.Constraint = False
3274: stepName = "profile3.Dimensions.AddLength"
3275: dimension5 = profile3.Dimensions.AddLength(line4)
3276: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
3277: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
3278: stepName = "profile3.Dimensions.Constraint"
3279: profile3.Dimensions.Constraint = False
3280: stepName = "profile3.Dimensions.AddCircularDiameter"
3281: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
3282: stepName = "profile3.Lines2d.AddBy2Points"
3283: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
3284: stepName = "profile3.Dimensions.Constraint"
3285: profile3.Dimensions.Constraint = False
3286: stepName = "profile3.Dimensions.AddLength"
3287: dimension9 = profile3.Dimensions.AddLength(line8)
3288: stepName = "profile3.Relations2d.AddKeypoint"
3289: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
3290: stepName = "profile3.Relations2d.AddKeypoint"
3291: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
3292: stepName = "profile3.Relations2d.AddFix"
3293: profile3.Relations2d.AddFix(line4)
3294: stepName = "profile3.End"
3295: validation10 = profile3.[End](12)
3296: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3297: stepName = "profile3.Visible"
3298: profile3.Visible = False
3299: stepName = "helpers.BasePlane"
3300: plane11 = BasePlane(doc, "YZ")
3301: stepName = "doc.ProfileSets.Add"
3302: ps12 = doc.ProfileSets.Add()
3303: stepName = "ps12.Profiles.Add"
3304: profile13 = ps12.Profiles.Add(plane11)
3305: stepName = "profile13.Circles2d.AddByCenterRadius"
3306: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.002)
3307: stepName = "profile13.Relations2d.AddFix"
3308: profile13.Relations2d.AddFix(circle14)
3309: stepName = "profile13.Dimensions.Constraint"
3310: profile13.Dimensions.Constraint = False
3311: stepName = "profile13.Dimensions.AddCircularDiameter"
3312: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
3313: stepName = "profile13.End"
3314: validation16 = profile13.[End](1)
3315: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
3316: stepName = "profile13.Visible"
3317: profile13.Visible = False
3318: stepName = "helpers.BodyVolume"
3319: volume17 = BodyVolume(doc)
3320: stepName = "doc.Models.AddSweptProtrusion"
3321: array54 = TypedArray("Profile", New Object() {profile3})
3322: array55 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
3323: array56 = TypedArray("Profile", New Object() {profile13})
3324: array57 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
3325: array58 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
3326: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array54, array55, 1, array56, array57, array58, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
3327: stepName = "helpers.CheckFeature"
3328: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
3329: stepName = "model.SweptProtrusions.Item"
3330: feature18 = model.SweptProtrusions.Item(1)
            Case "P10b"
3332: stepName = "helpers.BasePlane"
3333: plane1 = BasePlane(doc, "XY")
3334: stepName = "doc.ProfileSets.Add"
3335: ps2 = doc.ProfileSets.Add()
3336: stepName = "ps2.Profiles.Add"
3337: profile3 = ps2.Profiles.Add(plane1)
3338: stepName = "profile3.Lines2d.AddBy2Points"
3339: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
3340: stepName = "profile3.Dimensions.Constraint"
3341: profile3.Dimensions.Constraint = False
3342: stepName = "profile3.Dimensions.AddLength"
3343: dimension5 = profile3.Dimensions.AddLength(line4)
3344: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
3345: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
3346: stepName = "profile3.Dimensions.Constraint"
3347: profile3.Dimensions.Constraint = False
3348: stepName = "profile3.Dimensions.AddCircularDiameter"
3349: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
3350: stepName = "profile3.Lines2d.AddBy2Points"
3351: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
3352: stepName = "profile3.Dimensions.Constraint"
3353: profile3.Dimensions.Constraint = False
3354: stepName = "profile3.Dimensions.AddLength"
3355: dimension9 = profile3.Dimensions.AddLength(line8)
3356: stepName = "profile3.Relations2d.AddKeypoint"
3357: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
3358: stepName = "profile3.Relations2d.AddKeypoint"
3359: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
3360: stepName = "profile3.Relations2d.AddFix"
3361: profile3.Relations2d.AddFix(line4)
3362: stepName = "profile3.End"
3363: validation10 = profile3.[End](12)
3364: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3365: stepName = "profile3.Visible"
3366: profile3.Visible = False
3367: stepName = "helpers.BasePlane"
3368: plane11 = BasePlane(doc, "YZ")
3369: stepName = "doc.ProfileSets.Add"
3370: ps12 = doc.ProfileSets.Add()
3371: stepName = "ps12.Profiles.Add"
3372: profile13 = ps12.Profiles.Add(plane11)
3373: stepName = "profile13.Circles2d.AddByCenterRadius"
3374: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.0025)
3375: stepName = "profile13.Relations2d.AddFix"
3376: profile13.Relations2d.AddFix(circle14)
3377: stepName = "profile13.Dimensions.Constraint"
3378: profile13.Dimensions.Constraint = False
3379: stepName = "profile13.Dimensions.AddCircularDiameter"
3380: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
3381: stepName = "profile13.End"
3382: validation16 = profile13.[End](1)
3383: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
3384: stepName = "profile13.Visible"
3385: profile13.Visible = False
3386: stepName = "helpers.BodyVolume"
3387: volume17 = BodyVolume(doc)
3388: stepName = "doc.Models.AddSweptProtrusion"
3389: array59 = TypedArray("Profile", New Object() {profile3})
3390: array60 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
3391: array61 = TypedArray("Profile", New Object() {profile13})
3392: array62 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
3393: array63 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
3394: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array59, array60, 1, array61, array62, array63, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
3395: stepName = "helpers.CheckFeature"
3396: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
3397: stepName = "model.SweptProtrusions.Item"
3398: feature18 = model.SweptProtrusions.Item(1)
            Case "P11a"
3400: stepName = "helpers.BasePlane"
3401: plane1 = BasePlane(doc, "XY")
3402: stepName = "doc.ProfileSets.Add"
3403: ps2 = doc.ProfileSets.Add()
3404: stepName = "ps2.Profiles.Add"
3405: profile3 = ps2.Profiles.Add(plane1)
3406: stepName = "profile3.Lines2d.AddBy2Points"
3407: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
3408: stepName = "profile3.Lines2d.AddBy2Points"
3409: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
3410: stepName = "profile3.Lines2d.AddBy2Points"
3411: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
3412: stepName = "profile3.Lines2d.AddBy2Points"
3413: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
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
3433: validation10 = profile3.[End](1)
3434: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3435: stepName = "profile3.Visible"
3436: profile3.Visible = False
3437: stepName = "helpers.BasePlane"
3438: plane11 = BasePlane(doc, "XY")
3439: stepName = "doc.RefPlanes.AddParallelByDistance"
3440: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 2, 2))
3441: stepName = "doc.ProfileSets.Add"
3442: ps13 = doc.ProfileSets.Add()
3443: stepName = "ps13.Profiles.Add"
3444: profile14 = ps13.Profiles.Add(plane12)
3445: stepName = "profile14.Circles2d.AddByCenterRadius"
3446: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.03, 0), Coordinate(profile14, 0.0, 0.0, 0.03, 1), 0.005)
3447: stepName = "profile14.Relations2d.AddFix"
3448: profile14.Relations2d.AddFix(circle15)
3449: stepName = "profile14.Dimensions.Constraint"
3450: profile14.Dimensions.Constraint = False
3451: stepName = "profile14.Dimensions.AddCircularDiameter"
3452: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
3453: stepName = "profile14.End"
3454: validation17 = profile14.[End](1)
3455: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
3456: stepName = "profile14.Visible"
3457: profile14.Visible = False
3458: stepName = "helpers.ValidateLoftSections"
3459: array64 = TypedArray("Profile", New Object() {profile3, profile14})
3460: array65 = TypedArray("Object", New Object() {plane1, plane12})
3461: ValidateLoftSections(array64, array65)
3462: stepName = "helpers.BodyVolume"
3463: volume18 = BodyVolume(doc)
3464: stepName = "doc.Models.AddLoftedProtrusion"
3465: array66 = TypedArray("Profile", New Object() {profile3, profile14})
3466: array67 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
3467: array68 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1)}), TypedArray("Double", New Object() {0, 0})})
3468: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array66, array67, array68, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
3469: stepName = "helpers.CheckFeature"
3470: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
3471: stepName = "model.LoftedProtrusions.Item"
3472: feature19 = model.LoftedProtrusions.Item(1)
            Case "P11b"
3474: stepName = "helpers.BasePlane"
3475: plane1 = BasePlane(doc, "XY")
3476: stepName = "doc.ProfileSets.Add"
3477: ps2 = doc.ProfileSets.Add()
3478: stepName = "ps2.Profiles.Add"
3479: profile3 = ps2.Profiles.Add(plane1)
3480: stepName = "profile3.Lines2d.AddBy2Points"
3481: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
3482: stepName = "profile3.Lines2d.AddBy2Points"
3483: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
3484: stepName = "profile3.Lines2d.AddBy2Points"
3485: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
3486: stepName = "profile3.Lines2d.AddBy2Points"
3487: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
3488: stepName = "profile3.Relations2d.AddKeypoint"
3489: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3490: stepName = "profile3.Relations2d.AddKeypoint"
3491: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3492: stepName = "profile3.Relations2d.AddKeypoint"
3493: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3494: stepName = "profile3.Relations2d.AddKeypoint"
3495: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3496: stepName = "profile3.Relations2d.AddFix"
3497: profile3.Relations2d.AddFix(line4)
3498: stepName = "profile3.Relations2d.AddFix"
3499: profile3.Relations2d.AddFix(line6)
3500: stepName = "profile3.Dimensions.Constraint"
3501: profile3.Dimensions.Constraint = False
3502: stepName = "profile3.Dimensions.AddLength"
3503: dimension8 = profile3.Dimensions.AddLength(line4)
3504: stepName = "profile3.Dimensions.AddLength"
3505: dimension9 = profile3.Dimensions.AddLength(line5)
3506: stepName = "profile3.End"
3507: validation10 = profile3.[End](1)
3508: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3509: stepName = "profile3.Visible"
3510: profile3.Visible = False
3511: stepName = "helpers.BasePlane"
3512: plane11 = BasePlane(doc, "XY")
3513: stepName = "doc.RefPlanes.AddParallelByDistance"
3514: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.04, PlaneSide(plane11, 2, 2))
3515: stepName = "doc.ProfileSets.Add"
3516: ps13 = doc.ProfileSets.Add()
3517: stepName = "ps13.Profiles.Add"
3518: profile14 = ps13.Profiles.Add(plane12)
3519: stepName = "profile14.Circles2d.AddByCenterRadius"
3520: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.04, 0), Coordinate(profile14, 0.0, 0.0, 0.04, 1), 0.005)
3521: stepName = "profile14.Relations2d.AddFix"
3522: profile14.Relations2d.AddFix(circle15)
3523: stepName = "profile14.Dimensions.Constraint"
3524: profile14.Dimensions.Constraint = False
3525: stepName = "profile14.Dimensions.AddCircularDiameter"
3526: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
3527: stepName = "profile14.End"
3528: validation17 = profile14.[End](1)
3529: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
3530: stepName = "profile14.Visible"
3531: profile14.Visible = False
3532: stepName = "helpers.ValidateLoftSections"
3533: array69 = TypedArray("Profile", New Object() {profile3, profile14})
3534: array70 = TypedArray("Object", New Object() {plane1, plane12})
3535: ValidateLoftSections(array69, array70)
3536: stepName = "helpers.BodyVolume"
3537: volume18 = BodyVolume(doc)
3538: stepName = "doc.Models.AddLoftedProtrusion"
3539: array71 = TypedArray("Profile", New Object() {profile3, profile14})
3540: array72 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
3541: array73 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1)}), TypedArray("Double", New Object() {0, 0})})
3542: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array71, array72, array73, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
3543: stepName = "helpers.CheckFeature"
3544: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
3545: stepName = "model.LoftedProtrusions.Item"
3546: feature19 = model.LoftedProtrusions.Item(1)
            Case "P12a"
3548: stepName = "helpers.ParametricPlate"
3549: model = ParametricPlate(doc, "plate_w", 20, 30, 10, "plate_w/2")
3550: stepName = "helpers.CheckFeature"
3551: CheckFeature(doc, model, 0.0, "add", "parametric plate", True)
            Case "P12b"
3553: stepName = "helpers.ParametricPlate"
3554: model = ParametricPlate(doc, "plate_w", 25, 30, 12.5, "plate_w/2")
3555: stepName = "helpers.CheckFeature"
3556: CheckFeature(doc, model, 0.0, "add", "parametric plate", True)
            Case "P13a"
3558: stepName = "helpers.BasePlane"
3559: plane1 = BasePlane(doc, "XY")
3560: stepName = "doc.RefPlanes.AddParallelByDistance"
3561: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.015, PlaneSide(plane1, 2, 2))
3562: stepName = "doc.ProfileSets.Add"
3563: ps3 = doc.ProfileSets.Add()
3564: stepName = "ps3.Profiles.Add"
3565: profile4 = ps3.Profiles.Add(plane2)
3566: stepName = "profile4.Circles2d.AddByCenterRadius"
3567: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.015, 0), Coordinate(profile4, 0.0, 0.0, 0.015, 1), 0.005)
3568: stepName = "profile4.Relations2d.AddFix"
3569: profile4.Relations2d.AddFix(circle5)
3570: stepName = "profile4.Dimensions.Constraint"
3571: profile4.Dimensions.Constraint = False
3572: stepName = "profile4.Dimensions.AddCircularDiameter"
3573: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
3574: stepName = "profile4.End"
3575: validation7 = profile4.[End](12)
3576: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
3577: stepName = "profile4.Visible"
3578: profile4.Visible = False
3579: stepName = "helpers.BodyVolume"
3580: volume8 = BodyVolume(doc)
3581: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3582: array74 = TypedArray("Profile", New Object() {profile4})
3583: model = doc.Models.AddFiniteExtrudedProtrusion(1, array74, PlaneSide(plane2, 2, 2), 0.005)
3584: stepName = "helpers.CheckFeature"
3585: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3586: stepName = "model.ExtrudedProtrusions.Item"
3587: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P13b"
3589: stepName = "helpers.BasePlane"
3590: plane1 = BasePlane(doc, "XY")
3591: stepName = "doc.RefPlanes.AddParallelByDistance"
3592: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.02, PlaneSide(plane1, 2, 2))
3593: stepName = "doc.ProfileSets.Add"
3594: ps3 = doc.ProfileSets.Add()
3595: stepName = "ps3.Profiles.Add"
3596: profile4 = ps3.Profiles.Add(plane2)
3597: stepName = "profile4.Circles2d.AddByCenterRadius"
3598: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.02, 0), Coordinate(profile4, 0.0, 0.0, 0.02, 1), 0.005)
3599: stepName = "profile4.Relations2d.AddFix"
3600: profile4.Relations2d.AddFix(circle5)
3601: stepName = "profile4.Dimensions.Constraint"
3602: profile4.Dimensions.Constraint = False
3603: stepName = "profile4.Dimensions.AddCircularDiameter"
3604: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
3605: stepName = "profile4.End"
3606: validation7 = profile4.[End](12)
3607: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
3608: stepName = "profile4.Visible"
3609: profile4.Visible = False
3610: stepName = "helpers.BodyVolume"
3611: volume8 = BodyVolume(doc)
3612: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3613: array75 = TypedArray("Profile", New Object() {profile4})
3614: model = doc.Models.AddFiniteExtrudedProtrusion(1, array75, PlaneSide(plane2, 2, 2), 0.005)
3615: stepName = "helpers.CheckFeature"
3616: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3617: stepName = "model.ExtrudedProtrusions.Item"
3618: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P14a"
3620: stepName = "helpers.Path3D"
3621: array76 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 0.02, 0.0, 0.0, 0.02, 0.02, 0.01})
3622: path1 = Path3D(doc, array76)
3623: stepName = "helpers.BasePlane"
3624: plane2 = BasePlane(doc, "YZ")
3625: stepName = "doc.ProfileSets.Add"
3626: ps3 = doc.ProfileSets.Add()
3627: stepName = "ps3.Profiles.Add"
3628: profile4 = ps3.Profiles.Add(plane2)
3629: stepName = "profile4.Circles2d.AddByCenterRadius"
3630: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.0, 0), Coordinate(profile4, 0.0, 0.0, 0.0, 1), 0.0015)
3631: stepName = "profile4.Relations2d.AddFix"
3632: profile4.Relations2d.AddFix(circle5)
3633: stepName = "profile4.Dimensions.Constraint"
3634: profile4.Dimensions.Constraint = False
3635: stepName = "profile4.Dimensions.AddCircularDiameter"
3636: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
3637: stepName = "profile4.End"
3638: validation7 = profile4.[End](1)
3639: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
3640: stepName = "profile4.Visible"
3641: profile4.Visible = False
3642: stepName = "helpers.BodyVolume"
3643: volume8 = BodyVolume(doc)
3644: stepName = "helpers.Sweep3D"
3645: model = Sweep3D(doc, path1, profile4)
3646: stepName = "helpers.CheckFeature"
3647: CheckFeature(doc, model, volume8, "add", "doc.Models.AddSweptProtrusion", True)
3648: stepName = "model.SweptProtrusions.Item"
3649: feature9 = model.SweptProtrusions.Item(1)
            Case "P14b"
3651: stepName = "helpers.Path3D"
3652: array77 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 0.02, 0.0, 0.0, 0.02, 0.02, 0.015})
3653: path1 = Path3D(doc, array77)
3654: stepName = "helpers.BasePlane"
3655: plane2 = BasePlane(doc, "YZ")
3656: stepName = "doc.ProfileSets.Add"
3657: ps3 = doc.ProfileSets.Add()
3658: stepName = "ps3.Profiles.Add"
3659: profile4 = ps3.Profiles.Add(plane2)
3660: stepName = "profile4.Circles2d.AddByCenterRadius"
3661: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.0, 0), Coordinate(profile4, 0.0, 0.0, 0.0, 1), 0.0015)
3662: stepName = "profile4.Relations2d.AddFix"
3663: profile4.Relations2d.AddFix(circle5)
3664: stepName = "profile4.Dimensions.Constraint"
3665: profile4.Dimensions.Constraint = False
3666: stepName = "profile4.Dimensions.AddCircularDiameter"
3667: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
3668: stepName = "profile4.End"
3669: validation7 = profile4.[End](1)
3670: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
3671: stepName = "profile4.Visible"
3672: profile4.Visible = False
3673: stepName = "helpers.BodyVolume"
3674: volume8 = BodyVolume(doc)
3675: stepName = "helpers.Sweep3D"
3676: model = Sweep3D(doc, path1, profile4)
3677: stepName = "helpers.CheckFeature"
3678: CheckFeature(doc, model, volume8, "add", "doc.Models.AddSweptProtrusion", True)
3679: stepName = "model.SweptProtrusions.Item"
3680: feature9 = model.SweptProtrusions.Item(1)
            Case "P15a"
3682: stepName = "helpers.BasePlane"
3683: plane1 = BasePlane(doc, "XY")
3684: stepName = "doc.ProfileSets.Add"
3685: ps2 = doc.ProfileSets.Add()
3686: stepName = "ps2.Profiles.Add"
3687: profile3 = ps2.Profiles.Add(plane1)
3688: stepName = "profile3.Lines2d.AddBy2Points"
3689: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3690: stepName = "profile3.Lines2d.AddBy2Points"
3691: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3692: stepName = "profile3.Lines2d.AddBy2Points"
3693: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3694: stepName = "profile3.Lines2d.AddBy2Points"
3695: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3696: stepName = "profile3.Relations2d.AddKeypoint"
3697: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3698: stepName = "profile3.Relations2d.AddKeypoint"
3699: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3700: stepName = "profile3.Relations2d.AddKeypoint"
3701: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3702: stepName = "profile3.Relations2d.AddKeypoint"
3703: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3704: stepName = "profile3.Relations2d.AddFix"
3705: profile3.Relations2d.AddFix(line4)
3706: stepName = "profile3.Relations2d.AddFix"
3707: profile3.Relations2d.AddFix(line6)
3708: stepName = "profile3.Dimensions.Constraint"
3709: profile3.Dimensions.Constraint = False
3710: stepName = "profile3.Dimensions.AddLength"
3711: dimension8 = profile3.Dimensions.AddLength(line4)
3712: stepName = "profile3.Dimensions.AddLength"
3713: dimension9 = profile3.Dimensions.AddLength(line5)
3714: stepName = "profile3.End"
3715: validation10 = profile3.[End](12)
3716: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3717: stepName = "profile3.Visible"
3718: profile3.Visible = False
3719: stepName = "helpers.BodyVolume"
3720: volume11 = BodyVolume(doc)
3721: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3722: array78 = TypedArray("Profile", New Object() {profile3})
3723: model = doc.Models.AddFiniteExtrudedProtrusion(1, array78, PlaneSide(plane1, 2, 2), 0.01)
3724: stepName = "helpers.CheckFeature"
3725: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3726: stepName = "model.ExtrudedProtrusions.Item"
3727: feature12 = model.ExtrudedProtrusions.Item(1)
3728: stepName = "helpers.ApplyAppearance"
3729: ApplyAppearance(doc, model, "red", "model")
            Case "P15b"
3731: stepName = "helpers.BasePlane"
3732: plane1 = BasePlane(doc, "XY")
3733: stepName = "doc.ProfileSets.Add"
3734: ps2 = doc.ProfileSets.Add()
3735: stepName = "ps2.Profiles.Add"
3736: profile3 = ps2.Profiles.Add(plane1)
3737: stepName = "profile3.Lines2d.AddBy2Points"
3738: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3739: stepName = "profile3.Lines2d.AddBy2Points"
3740: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3741: stepName = "profile3.Lines2d.AddBy2Points"
3742: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3743: stepName = "profile3.Lines2d.AddBy2Points"
3744: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3745: stepName = "profile3.Relations2d.AddKeypoint"
3746: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3747: stepName = "profile3.Relations2d.AddKeypoint"
3748: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3749: stepName = "profile3.Relations2d.AddKeypoint"
3750: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3751: stepName = "profile3.Relations2d.AddKeypoint"
3752: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3753: stepName = "profile3.Relations2d.AddFix"
3754: profile3.Relations2d.AddFix(line4)
3755: stepName = "profile3.Relations2d.AddFix"
3756: profile3.Relations2d.AddFix(line6)
3757: stepName = "profile3.Dimensions.Constraint"
3758: profile3.Dimensions.Constraint = False
3759: stepName = "profile3.Dimensions.AddLength"
3760: dimension8 = profile3.Dimensions.AddLength(line4)
3761: stepName = "profile3.Dimensions.AddLength"
3762: dimension9 = profile3.Dimensions.AddLength(line5)
3763: stepName = "profile3.End"
3764: validation10 = profile3.[End](12)
3765: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3766: stepName = "profile3.Visible"
3767: profile3.Visible = False
3768: stepName = "helpers.BodyVolume"
3769: volume11 = BodyVolume(doc)
3770: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3771: array79 = TypedArray("Profile", New Object() {profile3})
3772: model = doc.Models.AddFiniteExtrudedProtrusion(1, array79, PlaneSide(plane1, 2, 2), 0.01)
3773: stepName = "helpers.CheckFeature"
3774: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3775: stepName = "model.ExtrudedProtrusions.Item"
3776: feature12 = model.ExtrudedProtrusions.Item(1)
3777: stepName = "helpers.ApplyAppearance"
3778: ApplyAppearance(doc, model, "red", "model")
3779: stepName = "helpers.ApplyAppearance"
3780: ApplyAppearance(doc, model, "red", "model")
3781: stepName = "helpers.FaceAt"
3782: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
3783: stepName = "helpers.ApplyAppearance"
3784: ApplyAppearance(doc, face13, "blue", "face")
            Case "P16a"
3786: stepName = "helpers.BasePlane"
3787: plane1 = BasePlane(doc, "XY")
3788: stepName = "doc.ProfileSets.Add"
3789: ps2 = doc.ProfileSets.Add()
3790: stepName = "ps2.Profiles.Add"
3791: profile3 = ps2.Profiles.Add(plane1)
3792: stepName = "profile3.Circles2d.AddByCenterRadius"
3793: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
3794: stepName = "profile3.Relations2d.AddFix"
3795: profile3.Relations2d.AddFix(circle4)
3796: stepName = "profile3.Dimensions.Constraint"
3797: profile3.Dimensions.Constraint = False
3798: stepName = "profile3.Dimensions.AddCircularDiameter"
3799: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
3800: stepName = "profile3.End"
3801: validation6 = profile3.[End](12)
3802: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
3803: stepName = "profile3.Visible"
3804: profile3.Visible = False
3805: stepName = "helpers.BodyVolume"
3806: volume7 = BodyVolume(doc)
3807: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3808: array80 = TypedArray("Profile", New Object() {profile3})
3809: model = doc.Models.AddFiniteExtrudedProtrusion(1, array80, PlaneSide(plane1, 2, 2), 0.02)
3810: stepName = "helpers.CheckFeature"
3811: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3812: stepName = "model.ExtrudedProtrusions.Item"
3813: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "S01a"
3815: stepName = "helpers.BasePlane"
3816: plane1 = BasePlane(doc, "XY")
3817: stepName = "doc.ProfileSets.Add"
3818: ps2 = doc.ProfileSets.Add()
3819: stepName = "ps2.Profiles.Add"
3820: profile3 = ps2.Profiles.Add(plane1)
3821: stepName = "profile3.Lines2d.AddBy2Points"
3822: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3823: stepName = "profile3.Lines2d.AddBy2Points"
3824: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3825: stepName = "profile3.Lines2d.AddBy2Points"
3826: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3827: stepName = "profile3.Lines2d.AddBy2Points"
3828: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3829: stepName = "profile3.Relations2d.AddKeypoint"
3830: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3831: stepName = "profile3.Relations2d.AddKeypoint"
3832: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3833: stepName = "profile3.Relations2d.AddKeypoint"
3834: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3835: stepName = "profile3.Relations2d.AddKeypoint"
3836: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3837: stepName = "profile3.Relations2d.AddFix"
3838: profile3.Relations2d.AddFix(line4)
3839: stepName = "profile3.Relations2d.AddFix"
3840: profile3.Relations2d.AddFix(line6)
3841: stepName = "profile3.Dimensions.Constraint"
3842: profile3.Dimensions.Constraint = False
3843: stepName = "profile3.Dimensions.AddLength"
3844: dimension8 = profile3.Dimensions.AddLength(line4)
3845: stepName = "profile3.Dimensions.AddLength"
3846: dimension9 = profile3.Dimensions.AddLength(line5)
3847: stepName = "profile3.End"
3848: validation10 = profile3.[End](12)
3849: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3850: stepName = "profile3.Visible"
3851: profile3.Visible = False
3852: stepName = "doc.SetGlobalParameter"
3853: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
3854: stepName = "doc.SetGlobalParameter"
3855: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3856: stepName = "doc.SetGlobalParameter"
3857: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3858: stepName = "helpers.BodyVolume"
3859: volume11 = BodyVolume(doc)
3860: stepName = "doc.Models.AddBaseTab"
3861: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3862: stepName = "helpers.CheckFeature"
3863: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
            Case "S01b"
3865: stepName = "helpers.BasePlane"
3866: plane1 = BasePlane(doc, "XY")
3867: stepName = "doc.ProfileSets.Add"
3868: ps2 = doc.ProfileSets.Add()
3869: stepName = "ps2.Profiles.Add"
3870: profile3 = ps2.Profiles.Add(plane1)
3871: stepName = "profile3.Lines2d.AddBy2Points"
3872: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3873: stepName = "profile3.Lines2d.AddBy2Points"
3874: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3875: stepName = "profile3.Lines2d.AddBy2Points"
3876: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3877: stepName = "profile3.Lines2d.AddBy2Points"
3878: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3879: stepName = "profile3.Relations2d.AddKeypoint"
3880: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3881: stepName = "profile3.Relations2d.AddKeypoint"
3882: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3883: stepName = "profile3.Relations2d.AddKeypoint"
3884: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3885: stepName = "profile3.Relations2d.AddKeypoint"
3886: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3887: stepName = "profile3.Relations2d.AddFix"
3888: profile3.Relations2d.AddFix(line4)
3889: stepName = "profile3.Relations2d.AddFix"
3890: profile3.Relations2d.AddFix(line6)
3891: stepName = "profile3.Dimensions.Constraint"
3892: profile3.Dimensions.Constraint = False
3893: stepName = "profile3.Dimensions.AddLength"
3894: dimension8 = profile3.Dimensions.AddLength(line4)
3895: stepName = "profile3.Dimensions.AddLength"
3896: dimension9 = profile3.Dimensions.AddLength(line5)
3897: stepName = "profile3.End"
3898: validation10 = profile3.[End](12)
3899: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3900: stepName = "profile3.Visible"
3901: profile3.Visible = False
3902: stepName = "doc.SetGlobalParameter"
3903: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.0025)
3904: stepName = "doc.SetGlobalParameter"
3905: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3906: stepName = "doc.SetGlobalParameter"
3907: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3908: stepName = "helpers.BodyVolume"
3909: volume11 = BodyVolume(doc)
3910: stepName = "doc.Models.AddBaseTab"
3911: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3912: stepName = "helpers.CheckFeature"
3913: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
            Case "S02a"
3915: stepName = "helpers.BasePlane"
3916: plane1 = BasePlane(doc, "XY")
3917: stepName = "doc.ProfileSets.Add"
3918: ps2 = doc.ProfileSets.Add()
3919: stepName = "ps2.Profiles.Add"
3920: profile3 = ps2.Profiles.Add(plane1)
3921: stepName = "profile3.Lines2d.AddBy2Points"
3922: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3923: stepName = "profile3.Lines2d.AddBy2Points"
3924: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3925: stepName = "profile3.Lines2d.AddBy2Points"
3926: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3927: stepName = "profile3.Lines2d.AddBy2Points"
3928: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3929: stepName = "profile3.Relations2d.AddKeypoint"
3930: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3931: stepName = "profile3.Relations2d.AddKeypoint"
3932: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3933: stepName = "profile3.Relations2d.AddKeypoint"
3934: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3935: stepName = "profile3.Relations2d.AddKeypoint"
3936: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3937: stepName = "profile3.Relations2d.AddFix"
3938: profile3.Relations2d.AddFix(line4)
3939: stepName = "profile3.Relations2d.AddFix"
3940: profile3.Relations2d.AddFix(line6)
3941: stepName = "profile3.Dimensions.Constraint"
3942: profile3.Dimensions.Constraint = False
3943: stepName = "profile3.Dimensions.AddLength"
3944: dimension8 = profile3.Dimensions.AddLength(line4)
3945: stepName = "profile3.Dimensions.AddLength"
3946: dimension9 = profile3.Dimensions.AddLength(line5)
3947: stepName = "profile3.End"
3948: validation10 = profile3.[End](12)
3949: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3950: stepName = "profile3.Visible"
3951: profile3.Visible = False
3952: stepName = "doc.SetGlobalParameter"
3953: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
3954: stepName = "doc.SetGlobalParameter"
3955: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3956: stepName = "doc.SetGlobalParameter"
3957: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3958: stepName = "helpers.BodyVolume"
3959: volume11 = BodyVolume(doc)
3960: stepName = "doc.Models.AddBaseTab"
3961: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3962: stepName = "helpers.CheckFeature"
3963: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
3964: stepName = "helpers.EdgeAt"
3965: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
3966: stepName = "helpers.FlangeDiagnostic"
3967: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
3968: stepName = "helpers.BodyVolume"
3969: volume15 = BodyVolume(doc)
3970: stepName = "model.MultiEdgeFlanges.Add"
3971: array81 = TypedArray("Object", New Object() {edge12})
3972: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array81, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
3973: stepName = "helpers.CheckFeature"
3974: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02b"
3976: stepName = "helpers.BasePlane"
3977: plane1 = BasePlane(doc, "XY")
3978: stepName = "doc.ProfileSets.Add"
3979: ps2 = doc.ProfileSets.Add()
3980: stepName = "ps2.Profiles.Add"
3981: profile3 = ps2.Profiles.Add(plane1)
3982: stepName = "profile3.Lines2d.AddBy2Points"
3983: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3984: stepName = "profile3.Lines2d.AddBy2Points"
3985: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3986: stepName = "profile3.Lines2d.AddBy2Points"
3987: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3988: stepName = "profile3.Lines2d.AddBy2Points"
3989: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3990: stepName = "profile3.Relations2d.AddKeypoint"
3991: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3992: stepName = "profile3.Relations2d.AddKeypoint"
3993: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3994: stepName = "profile3.Relations2d.AddKeypoint"
3995: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3996: stepName = "profile3.Relations2d.AddKeypoint"
3997: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3998: stepName = "profile3.Relations2d.AddFix"
3999: profile3.Relations2d.AddFix(line4)
4000: stepName = "profile3.Relations2d.AddFix"
4001: profile3.Relations2d.AddFix(line6)
4002: stepName = "profile3.Dimensions.Constraint"
4003: profile3.Dimensions.Constraint = False
4004: stepName = "profile3.Dimensions.AddLength"
4005: dimension8 = profile3.Dimensions.AddLength(line4)
4006: stepName = "profile3.Dimensions.AddLength"
4007: dimension9 = profile3.Dimensions.AddLength(line5)
4008: stepName = "profile3.End"
4009: validation10 = profile3.[End](12)
4010: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4011: stepName = "profile3.Visible"
4012: profile3.Visible = False
4013: stepName = "doc.SetGlobalParameter"
4014: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4015: stepName = "doc.SetGlobalParameter"
4016: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4017: stepName = "doc.SetGlobalParameter"
4018: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4019: stepName = "helpers.BodyVolume"
4020: volume11 = BodyVolume(doc)
4021: stepName = "doc.Models.AddBaseTab"
4022: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4023: stepName = "helpers.CheckFeature"
4024: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4025: stepName = "helpers.EdgeAt"
4026: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4027: stepName = "helpers.FlangeDiagnostic"
4028: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.025, 0.001, 0.44, 1.5707963267948966)
4029: stepName = "helpers.BodyVolume"
4030: volume15 = BodyVolume(doc)
4031: stepName = "model.MultiEdgeFlanges.Add"
4032: array82 = TypedArray("Object", New Object() {edge12})
4033: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array82, 2, 0.025, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4034: stepName = "helpers.CheckFeature"
4035: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02c"
4037: stepName = "helpers.BasePlane"
4038: plane1 = BasePlane(doc, "XY")
4039: stepName = "doc.ProfileSets.Add"
4040: ps2 = doc.ProfileSets.Add()
4041: stepName = "ps2.Profiles.Add"
4042: profile3 = ps2.Profiles.Add(plane1)
4043: stepName = "profile3.Lines2d.AddBy2Points"
4044: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4045: stepName = "profile3.Lines2d.AddBy2Points"
4046: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4047: stepName = "profile3.Lines2d.AddBy2Points"
4048: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4049: stepName = "profile3.Lines2d.AddBy2Points"
4050: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4051: stepName = "profile3.Relations2d.AddKeypoint"
4052: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4053: stepName = "profile3.Relations2d.AddKeypoint"
4054: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4055: stepName = "profile3.Relations2d.AddKeypoint"
4056: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4057: stepName = "profile3.Relations2d.AddKeypoint"
4058: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4059: stepName = "profile3.Relations2d.AddFix"
4060: profile3.Relations2d.AddFix(line4)
4061: stepName = "profile3.Relations2d.AddFix"
4062: profile3.Relations2d.AddFix(line6)
4063: stepName = "profile3.Dimensions.Constraint"
4064: profile3.Dimensions.Constraint = False
4065: stepName = "profile3.Dimensions.AddLength"
4066: dimension8 = profile3.Dimensions.AddLength(line4)
4067: stepName = "profile3.Dimensions.AddLength"
4068: dimension9 = profile3.Dimensions.AddLength(line5)
4069: stepName = "profile3.End"
4070: validation10 = profile3.[End](12)
4071: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4072: stepName = "profile3.Visible"
4073: profile3.Visible = False
4074: stepName = "doc.SetGlobalParameter"
4075: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4076: stepName = "doc.SetGlobalParameter"
4077: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4078: stepName = "doc.SetGlobalParameter"
4079: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4080: stepName = "helpers.BodyVolume"
4081: volume11 = BodyVolume(doc)
4082: stepName = "doc.Models.AddBaseTab"
4083: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4084: stepName = "helpers.CheckFeature"
4085: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4086: stepName = "helpers.EdgeAt"
4087: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4088: stepName = "helpers.FlangeDiagnostic"
4089: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.0471975511965976)
4090: stepName = "helpers.BodyVolume"
4091: volume15 = BodyVolume(doc)
4092: stepName = "model.MultiEdgeFlanges.Add"
4093: array83 = TypedArray("Object", New Object() {edge12})
4094: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array83, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.0471975511965976, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4095: stepName = "helpers.CheckFeature"
4096: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02d"
4098: stepName = "helpers.BasePlane"
4099: plane1 = BasePlane(doc, "XY")
4100: stepName = "doc.ProfileSets.Add"
4101: ps2 = doc.ProfileSets.Add()
4102: stepName = "ps2.Profiles.Add"
4103: profile3 = ps2.Profiles.Add(plane1)
4104: stepName = "profile3.Lines2d.AddBy2Points"
4105: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4106: stepName = "profile3.Lines2d.AddBy2Points"
4107: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4108: stepName = "profile3.Lines2d.AddBy2Points"
4109: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4110: stepName = "profile3.Lines2d.AddBy2Points"
4111: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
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
4135: stepName = "doc.SetGlobalParameter"
4136: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4137: stepName = "doc.SetGlobalParameter"
4138: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4139: stepName = "doc.SetGlobalParameter"
4140: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4141: stepName = "helpers.BodyVolume"
4142: volume11 = BodyVolume(doc)
4143: stepName = "doc.Models.AddBaseTab"
4144: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4145: stepName = "helpers.CheckFeature"
4146: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4147: stepName = "helpers.EdgeAt"
4148: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4149: stepName = "helpers.FlangeDiagnostic"
4150: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4151: stepName = "helpers.BodyVolume"
4152: volume15 = BodyVolume(doc)
4153: stepName = "model.MultiEdgeFlanges.Add"
4154: array84 = TypedArray("Object", New Object() {edge12})
4155: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array84, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igInsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4156: stepName = "helpers.CheckFeature"
4157: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02e"
4159: stepName = "helpers.BasePlane"
4160: plane1 = BasePlane(doc, "XY")
4161: stepName = "doc.ProfileSets.Add"
4162: ps2 = doc.ProfileSets.Add()
4163: stepName = "ps2.Profiles.Add"
4164: profile3 = ps2.Profiles.Add(plane1)
4165: stepName = "profile3.Lines2d.AddBy2Points"
4166: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4167: stepName = "profile3.Lines2d.AddBy2Points"
4168: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4169: stepName = "profile3.Lines2d.AddBy2Points"
4170: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4171: stepName = "profile3.Lines2d.AddBy2Points"
4172: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4173: stepName = "profile3.Relations2d.AddKeypoint"
4174: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4175: stepName = "profile3.Relations2d.AddKeypoint"
4176: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4177: stepName = "profile3.Relations2d.AddKeypoint"
4178: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4179: stepName = "profile3.Relations2d.AddKeypoint"
4180: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4181: stepName = "profile3.Relations2d.AddFix"
4182: profile3.Relations2d.AddFix(line4)
4183: stepName = "profile3.Relations2d.AddFix"
4184: profile3.Relations2d.AddFix(line6)
4185: stepName = "profile3.Dimensions.Constraint"
4186: profile3.Dimensions.Constraint = False
4187: stepName = "profile3.Dimensions.AddLength"
4188: dimension8 = profile3.Dimensions.AddLength(line4)
4189: stepName = "profile3.Dimensions.AddLength"
4190: dimension9 = profile3.Dimensions.AddLength(line5)
4191: stepName = "profile3.End"
4192: validation10 = profile3.[End](12)
4193: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4194: stepName = "profile3.Visible"
4195: profile3.Visible = False
4196: stepName = "doc.SetGlobalParameter"
4197: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4198: stepName = "doc.SetGlobalParameter"
4199: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4200: stepName = "doc.SetGlobalParameter"
4201: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4202: stepName = "helpers.BodyVolume"
4203: volume11 = BodyVolume(doc)
4204: stepName = "doc.Models.AddBaseTab"
4205: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4206: stepName = "helpers.CheckFeature"
4207: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4208: stepName = "helpers.EdgeAt"
4209: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4210: stepName = "helpers.FlangeDiagnostic"
4211: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4212: stepName = "helpers.BodyVolume"
4213: volume15 = BodyVolume(doc)
4214: stepName = "model.MultiEdgeFlanges.Add"
4215: array85 = TypedArray("Object", New Object() {edge12})
4216: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array85, 2, 0.02, ApiConstant("FeaturePropertyConstants", "igOutside"), System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4217: stepName = "helpers.CheckFeature"
4218: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02f"
4220: stepName = "helpers.BasePlane"
4221: plane1 = BasePlane(doc, "XY")
4222: stepName = "doc.ProfileSets.Add"
4223: ps2 = doc.ProfileSets.Add()
4224: stepName = "ps2.Profiles.Add"
4225: profile3 = ps2.Profiles.Add(plane1)
4226: stepName = "profile3.Lines2d.AddBy2Points"
4227: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4228: stepName = "profile3.Lines2d.AddBy2Points"
4229: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4230: stepName = "profile3.Lines2d.AddBy2Points"
4231: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4232: stepName = "profile3.Lines2d.AddBy2Points"
4233: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4234: stepName = "profile3.Relations2d.AddKeypoint"
4235: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4236: stepName = "profile3.Relations2d.AddKeypoint"
4237: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4238: stepName = "profile3.Relations2d.AddKeypoint"
4239: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4240: stepName = "profile3.Relations2d.AddKeypoint"
4241: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4242: stepName = "profile3.Relations2d.AddFix"
4243: profile3.Relations2d.AddFix(line4)
4244: stepName = "profile3.Relations2d.AddFix"
4245: profile3.Relations2d.AddFix(line6)
4246: stepName = "profile3.Dimensions.Constraint"
4247: profile3.Dimensions.Constraint = False
4248: stepName = "profile3.Dimensions.AddLength"
4249: dimension8 = profile3.Dimensions.AddLength(line4)
4250: stepName = "profile3.Dimensions.AddLength"
4251: dimension9 = profile3.Dimensions.AddLength(line5)
4252: stepName = "profile3.End"
4253: validation10 = profile3.[End](12)
4254: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4255: stepName = "profile3.Visible"
4256: profile3.Visible = False
4257: stepName = "doc.SetGlobalParameter"
4258: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4259: stepName = "doc.SetGlobalParameter"
4260: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4261: stepName = "doc.SetGlobalParameter"
4262: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4263: stepName = "helpers.BodyVolume"
4264: volume11 = BodyVolume(doc)
4265: stepName = "doc.Models.AddBaseTab"
4266: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4267: stepName = "helpers.CheckFeature"
4268: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4269: stepName = "helpers.EdgeAt"
4270: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4271: stepName = "helpers.FlangeExtent"
4272: extent13 = FlangeExtent(edge12, "width")
4273: stepName = "helpers.FlangeWidth1"
4274: width114 = FlangeWidth1(edge12, "width", 0.02, 0.05)
4275: stepName = "helpers.FlangeWidth2"
4276: width215 = FlangeWidth2(edge12, "width", 0.02, 0.05)
4277: stepName = "helpers.FlangeDiagnostic"
4278: diagnostic16 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4279: stepName = "helpers.BodyVolume"
4280: volume18 = BodyVolume(doc)
4281: stepName = "model.MultiEdgeFlanges.Add"
4282: array86 = TypedArray("Object", New Object() {edge12})
4283: flange17 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array86, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, extent13, width114, width215, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4284: stepName = "helpers.CheckFeature"
4285: CheckFeature(doc, flange17, volume18, "add", "model.MultiEdgeFlanges.Add", False)
4286: stepName = "helpers.PartialFlange"
4287: PartialFlange(doc, model, 0.02, 0.05, -1.0)
            Case "S02g"
4289: stepName = "helpers.BasePlane"
4290: plane1 = BasePlane(doc, "XY")
4291: stepName = "doc.ProfileSets.Add"
4292: ps2 = doc.ProfileSets.Add()
4293: stepName = "ps2.Profiles.Add"
4294: profile3 = ps2.Profiles.Add(plane1)
4295: stepName = "profile3.Lines2d.AddBy2Points"
4296: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4297: stepName = "profile3.Lines2d.AddBy2Points"
4298: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4299: stepName = "profile3.Lines2d.AddBy2Points"
4300: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4301: stepName = "profile3.Lines2d.AddBy2Points"
4302: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4303: stepName = "profile3.Relations2d.AddKeypoint"
4304: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4305: stepName = "profile3.Relations2d.AddKeypoint"
4306: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4307: stepName = "profile3.Relations2d.AddKeypoint"
4308: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4309: stepName = "profile3.Relations2d.AddKeypoint"
4310: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4311: stepName = "profile3.Relations2d.AddFix"
4312: profile3.Relations2d.AddFix(line4)
4313: stepName = "profile3.Relations2d.AddFix"
4314: profile3.Relations2d.AddFix(line6)
4315: stepName = "profile3.Dimensions.Constraint"
4316: profile3.Dimensions.Constraint = False
4317: stepName = "profile3.Dimensions.AddLength"
4318: dimension8 = profile3.Dimensions.AddLength(line4)
4319: stepName = "profile3.Dimensions.AddLength"
4320: dimension9 = profile3.Dimensions.AddLength(line5)
4321: stepName = "profile3.End"
4322: validation10 = profile3.[End](12)
4323: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4324: stepName = "profile3.Visible"
4325: profile3.Visible = False
4326: stepName = "doc.SetGlobalParameter"
4327: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4328: stepName = "doc.SetGlobalParameter"
4329: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4330: stepName = "doc.SetGlobalParameter"
4331: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4332: stepName = "helpers.BodyVolume"
4333: volume11 = BodyVolume(doc)
4334: stepName = "doc.Models.AddBaseTab"
4335: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4336: stepName = "helpers.CheckFeature"
4337: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4338: stepName = "helpers.EdgeAt"
4339: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4340: stepName = "helpers.FlangeExtent"
4341: extent13 = FlangeExtent(edge12, "offset")
4342: stepName = "helpers.FlangeWidth1"
4343: width114 = FlangeWidth1(edge12, "offset", 0.01, 0.03)
4344: stepName = "helpers.FlangeWidth2"
4345: width215 = FlangeWidth2(edge12, "offset", 0.01, 0.03)
4346: stepName = "helpers.FlangeDiagnostic"
4347: diagnostic16 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4348: stepName = "helpers.BodyVolume"
4349: volume18 = BodyVolume(doc)
4350: stepName = "model.MultiEdgeFlanges.Add"
4351: array87 = TypedArray("Object", New Object() {edge12})
4352: flange17 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array87, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, extent13, width114, width215, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4353: stepName = "helpers.CheckFeature"
4354: CheckFeature(doc, flange17, volume18, "add", "model.MultiEdgeFlanges.Add", False)
4355: stepName = "helpers.PartialFlange"
4356: PartialFlange(doc, model, 0.01, -1.0, 0.03)
            Case "S02h"
4358: stepName = "helpers.BasePlane"
4359: plane1 = BasePlane(doc, "XY")
4360: stepName = "doc.ProfileSets.Add"
4361: ps2 = doc.ProfileSets.Add()
4362: stepName = "ps2.Profiles.Add"
4363: profile3 = ps2.Profiles.Add(plane1)
4364: stepName = "profile3.Lines2d.AddBy2Points"
4365: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4366: stepName = "profile3.Lines2d.AddBy2Points"
4367: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4368: stepName = "profile3.Lines2d.AddBy2Points"
4369: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4370: stepName = "profile3.Lines2d.AddBy2Points"
4371: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4372: stepName = "profile3.Relations2d.AddKeypoint"
4373: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4374: stepName = "profile3.Relations2d.AddKeypoint"
4375: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4376: stepName = "profile3.Relations2d.AddKeypoint"
4377: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4378: stepName = "profile3.Relations2d.AddKeypoint"
4379: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4380: stepName = "profile3.Relations2d.AddFix"
4381: profile3.Relations2d.AddFix(line4)
4382: stepName = "profile3.Relations2d.AddFix"
4383: profile3.Relations2d.AddFix(line6)
4384: stepName = "profile3.Dimensions.Constraint"
4385: profile3.Dimensions.Constraint = False
4386: stepName = "profile3.Dimensions.AddLength"
4387: dimension8 = profile3.Dimensions.AddLength(line4)
4388: stepName = "profile3.Dimensions.AddLength"
4389: dimension9 = profile3.Dimensions.AddLength(line5)
4390: stepName = "profile3.End"
4391: validation10 = profile3.[End](12)
4392: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4393: stepName = "profile3.Visible"
4394: profile3.Visible = False
4395: stepName = "doc.SetGlobalParameter"
4396: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4397: stepName = "doc.SetGlobalParameter"
4398: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4399: stepName = "doc.SetGlobalParameter"
4400: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4401: stepName = "helpers.BodyVolume"
4402: volume11 = BodyVolume(doc)
4403: stepName = "doc.Models.AddBaseTab"
4404: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4405: stepName = "helpers.CheckFeature"
4406: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4407: stepName = "helpers.EdgeAt"
4408: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4409: stepName = "helpers.FlangeDiagnostic"
4410: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4411: stepName = "helpers.BodyVolume"
4412: volume15 = BodyVolume(doc)
4413: stepName = "model.MultiEdgeFlanges.Add"
4414: array88 = TypedArray("Object", New Object() {edge12})
4415: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array88, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4416: stepName = "helpers.CheckFeature"
4417: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
4418: stepName = "helpers.FlangeRelief"
4419: FlangeRelief(flange14, "default", -1.0, 0.001)
            Case "S03a"
4421: stepName = "helpers.BasePlane"
4422: plane1 = BasePlane(doc, "XY")
4423: stepName = "doc.ProfileSets.Add"
4424: ps2 = doc.ProfileSets.Add()
4425: stepName = "ps2.Profiles.Add"
4426: profile3 = ps2.Profiles.Add(plane1)
4427: stepName = "profile3.Lines2d.AddBy2Points"
4428: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4429: stepName = "profile3.Lines2d.AddBy2Points"
4430: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4431: stepName = "profile3.Lines2d.AddBy2Points"
4432: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4433: stepName = "profile3.Lines2d.AddBy2Points"
4434: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4435: stepName = "profile3.Relations2d.AddKeypoint"
4436: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4437: stepName = "profile3.Relations2d.AddKeypoint"
4438: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4439: stepName = "profile3.Relations2d.AddKeypoint"
4440: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4441: stepName = "profile3.Relations2d.AddKeypoint"
4442: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4443: stepName = "profile3.Relations2d.AddFix"
4444: profile3.Relations2d.AddFix(line4)
4445: stepName = "profile3.Relations2d.AddFix"
4446: profile3.Relations2d.AddFix(line6)
4447: stepName = "profile3.Dimensions.Constraint"
4448: profile3.Dimensions.Constraint = False
4449: stepName = "profile3.Dimensions.AddLength"
4450: dimension8 = profile3.Dimensions.AddLength(line4)
4451: stepName = "profile3.Dimensions.AddLength"
4452: dimension9 = profile3.Dimensions.AddLength(line5)
4453: stepName = "profile3.End"
4454: validation10 = profile3.[End](12)
4455: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4456: stepName = "profile3.Visible"
4457: profile3.Visible = False
4458: stepName = "doc.SetGlobalParameter"
4459: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4460: stepName = "doc.SetGlobalParameter"
4461: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4462: stepName = "doc.SetGlobalParameter"
4463: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4464: stepName = "helpers.BodyVolume"
4465: volume11 = BodyVolume(doc)
4466: stepName = "doc.Models.AddBaseTab"
4467: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4468: stepName = "helpers.CheckFeature"
4469: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4470: stepName = "helpers.BodyVolume"
4471: volume12 = BodyVolume(doc)
4472: stepName = "helpers.MultiFlange"
4473: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
4474: stepName = "helpers.CheckFeature"
4475: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03b"
4477: stepName = "helpers.BasePlane"
4478: plane1 = BasePlane(doc, "XY")
4479: stepName = "doc.ProfileSets.Add"
4480: ps2 = doc.ProfileSets.Add()
4481: stepName = "ps2.Profiles.Add"
4482: profile3 = ps2.Profiles.Add(plane1)
4483: stepName = "profile3.Lines2d.AddBy2Points"
4484: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4485: stepName = "profile3.Lines2d.AddBy2Points"
4486: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4487: stepName = "profile3.Lines2d.AddBy2Points"
4488: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4489: stepName = "profile3.Lines2d.AddBy2Points"
4490: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4491: stepName = "profile3.Relations2d.AddKeypoint"
4492: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4493: stepName = "profile3.Relations2d.AddKeypoint"
4494: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4495: stepName = "profile3.Relations2d.AddKeypoint"
4496: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4497: stepName = "profile3.Relations2d.AddKeypoint"
4498: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4499: stepName = "profile3.Relations2d.AddFix"
4500: profile3.Relations2d.AddFix(line4)
4501: stepName = "profile3.Relations2d.AddFix"
4502: profile3.Relations2d.AddFix(line6)
4503: stepName = "profile3.Dimensions.Constraint"
4504: profile3.Dimensions.Constraint = False
4505: stepName = "profile3.Dimensions.AddLength"
4506: dimension8 = profile3.Dimensions.AddLength(line4)
4507: stepName = "profile3.Dimensions.AddLength"
4508: dimension9 = profile3.Dimensions.AddLength(line5)
4509: stepName = "profile3.End"
4510: validation10 = profile3.[End](12)
4511: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4512: stepName = "profile3.Visible"
4513: profile3.Visible = False
4514: stepName = "doc.SetGlobalParameter"
4515: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4516: stepName = "doc.SetGlobalParameter"
4517: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4518: stepName = "doc.SetGlobalParameter"
4519: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4520: stepName = "helpers.BodyVolume"
4521: volume11 = BodyVolume(doc)
4522: stepName = "doc.Models.AddBaseTab"
4523: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4524: stepName = "helpers.CheckFeature"
4525: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4526: stepName = "helpers.BodyVolume"
4527: volume12 = BodyVolume(doc)
4528: stepName = "helpers.MultiFlange"
4529: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""square"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
4530: stepName = "helpers.CheckFeature"
4531: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03c"
4533: stepName = "helpers.BasePlane"
4534: plane1 = BasePlane(doc, "XY")
4535: stepName = "doc.ProfileSets.Add"
4536: ps2 = doc.ProfileSets.Add()
4537: stepName = "ps2.Profiles.Add"
4538: profile3 = ps2.Profiles.Add(plane1)
4539: stepName = "profile3.Lines2d.AddBy2Points"
4540: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4541: stepName = "profile3.Lines2d.AddBy2Points"
4542: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4543: stepName = "profile3.Lines2d.AddBy2Points"
4544: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4545: stepName = "profile3.Lines2d.AddBy2Points"
4546: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4547: stepName = "profile3.Relations2d.AddKeypoint"
4548: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4549: stepName = "profile3.Relations2d.AddKeypoint"
4550: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4551: stepName = "profile3.Relations2d.AddKeypoint"
4552: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4553: stepName = "profile3.Relations2d.AddKeypoint"
4554: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4555: stepName = "profile3.Relations2d.AddFix"
4556: profile3.Relations2d.AddFix(line4)
4557: stepName = "profile3.Relations2d.AddFix"
4558: profile3.Relations2d.AddFix(line6)
4559: stepName = "profile3.Dimensions.Constraint"
4560: profile3.Dimensions.Constraint = False
4561: stepName = "profile3.Dimensions.AddLength"
4562: dimension8 = profile3.Dimensions.AddLength(line4)
4563: stepName = "profile3.Dimensions.AddLength"
4564: dimension9 = profile3.Dimensions.AddLength(line5)
4565: stepName = "profile3.End"
4566: validation10 = profile3.[End](12)
4567: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4568: stepName = "profile3.Visible"
4569: profile3.Visible = False
4570: stepName = "doc.SetGlobalParameter"
4571: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4572: stepName = "doc.SetGlobalParameter"
4573: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4574: stepName = "doc.SetGlobalParameter"
4575: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4576: stepName = "helpers.BodyVolume"
4577: volume11 = BodyVolume(doc)
4578: stepName = "doc.Models.AddBaseTab"
4579: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4580: stepName = "helpers.CheckFeature"
4581: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4582: stepName = "helpers.BodyVolume"
4583: volume12 = BodyVolume(doc)
4584: stepName = "helpers.MultiFlange"
4585: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""tear"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
4586: stepName = "helpers.CheckFeature"
4587: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03d"
4589: stepName = "helpers.BasePlane"
4590: plane1 = BasePlane(doc, "XY")
4591: stepName = "doc.ProfileSets.Add"
4592: ps2 = doc.ProfileSets.Add()
4593: stepName = "ps2.Profiles.Add"
4594: profile3 = ps2.Profiles.Add(plane1)
4595: stepName = "profile3.Lines2d.AddBy2Points"
4596: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4597: stepName = "profile3.Lines2d.AddBy2Points"
4598: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4599: stepName = "profile3.Lines2d.AddBy2Points"
4600: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4601: stepName = "profile3.Lines2d.AddBy2Points"
4602: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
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
4626: stepName = "doc.SetGlobalParameter"
4627: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4628: stepName = "doc.SetGlobalParameter"
4629: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4630: stepName = "doc.SetGlobalParameter"
4631: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4632: stepName = "helpers.BodyVolume"
4633: volume11 = BodyVolume(doc)
4634: stepName = "doc.Models.AddBaseTab"
4635: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4636: stepName = "helpers.CheckFeature"
4637: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4638: stepName = "helpers.BodyVolume"
4639: volume12 = BodyVolume(doc)
4640: stepName = "helpers.MultiFlange"
4641: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":5,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
4642: stepName = "helpers.CheckFeature"
4643: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03e"
4645: stepName = "helpers.BasePlane"
4646: plane1 = BasePlane(doc, "XY")
4647: stepName = "doc.ProfileSets.Add"
4648: ps2 = doc.ProfileSets.Add()
4649: stepName = "ps2.Profiles.Add"
4650: profile3 = ps2.Profiles.Add(plane1)
4651: stepName = "profile3.Lines2d.AddBy2Points"
4652: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4653: stepName = "profile3.Lines2d.AddBy2Points"
4654: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4655: stepName = "profile3.Lines2d.AddBy2Points"
4656: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4657: stepName = "profile3.Lines2d.AddBy2Points"
4658: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4659: stepName = "profile3.Relations2d.AddKeypoint"
4660: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4661: stepName = "profile3.Relations2d.AddKeypoint"
4662: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4663: stepName = "profile3.Relations2d.AddKeypoint"
4664: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4665: stepName = "profile3.Relations2d.AddKeypoint"
4666: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4667: stepName = "profile3.Relations2d.AddFix"
4668: profile3.Relations2d.AddFix(line4)
4669: stepName = "profile3.Relations2d.AddFix"
4670: profile3.Relations2d.AddFix(line6)
4671: stepName = "profile3.Dimensions.Constraint"
4672: profile3.Dimensions.Constraint = False
4673: stepName = "profile3.Dimensions.AddLength"
4674: dimension8 = profile3.Dimensions.AddLength(line4)
4675: stepName = "profile3.Dimensions.AddLength"
4676: dimension9 = profile3.Dimensions.AddLength(line5)
4677: stepName = "profile3.End"
4678: validation10 = profile3.[End](12)
4679: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4680: stepName = "profile3.Visible"
4681: profile3.Visible = False
4682: stepName = "doc.SetGlobalParameter"
4683: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4684: stepName = "doc.SetGlobalParameter"
4685: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4686: stepName = "doc.SetGlobalParameter"
4687: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4688: stepName = "helpers.BodyVolume"
4689: volume11 = BodyVolume(doc)
4690: stepName = "doc.Models.AddBaseTab"
4691: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4692: stepName = "helpers.CheckFeature"
4693: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4694: stepName = "helpers.BodyVolume"
4695: volume12 = BodyVolume(doc)
4696: stepName = "helpers.MultiFlange"
4697: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.8}", 0.002, 0.001, 0.44)
4698: stepName = "helpers.CheckFeature"
4699: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S04a"
4701: stepName = "helpers.BasePlane"
4702: plane1 = BasePlane(doc, "XY")
4703: stepName = "doc.ProfileSets.Add"
4704: ps2 = doc.ProfileSets.Add()
4705: stepName = "ps2.Profiles.Add"
4706: profile3 = ps2.Profiles.Add(plane1)
4707: stepName = "profile3.Lines2d.AddBy2Points"
4708: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4709: stepName = "profile3.Lines2d.AddBy2Points"
4710: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4711: stepName = "profile3.Lines2d.AddBy2Points"
4712: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4713: stepName = "profile3.Lines2d.AddBy2Points"
4714: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4715: stepName = "profile3.Relations2d.AddKeypoint"
4716: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4717: stepName = "profile3.Relations2d.AddKeypoint"
4718: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4719: stepName = "profile3.Relations2d.AddKeypoint"
4720: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4721: stepName = "profile3.Relations2d.AddKeypoint"
4722: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4723: stepName = "profile3.Relations2d.AddFix"
4724: profile3.Relations2d.AddFix(line4)
4725: stepName = "profile3.Relations2d.AddFix"
4726: profile3.Relations2d.AddFix(line6)
4727: stepName = "profile3.Dimensions.Constraint"
4728: profile3.Dimensions.Constraint = False
4729: stepName = "profile3.Dimensions.AddLength"
4730: dimension8 = profile3.Dimensions.AddLength(line4)
4731: stepName = "profile3.Dimensions.AddLength"
4732: dimension9 = profile3.Dimensions.AddLength(line5)
4733: stepName = "profile3.End"
4734: validation10 = profile3.[End](12)
4735: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4736: stepName = "profile3.Visible"
4737: profile3.Visible = False
4738: stepName = "doc.SetGlobalParameter"
4739: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4740: stepName = "doc.SetGlobalParameter"
4741: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4742: stepName = "doc.SetGlobalParameter"
4743: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4744: stepName = "helpers.BodyVolume"
4745: volume11 = BodyVolume(doc)
4746: stepName = "doc.Models.AddBaseTab"
4747: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4748: stepName = "helpers.CheckFeature"
4749: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4750: stepName = "helpers.EdgeAt"
4751: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4752: stepName = "helpers.FlangeDiagnostic"
4753: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4754: stepName = "helpers.BodyVolume"
4755: volume15 = BodyVolume(doc)
4756: stepName = "model.MultiEdgeFlanges.Add"
4757: array89 = TypedArray("Object", New Object() {edge12})
4758: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array89, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4759: stepName = "helpers.CheckFeature"
4760: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
4761: stepName = "helpers.BodyVolume"
4762: volume16 = BodyVolume(doc)
4763: stepName = "helpers.MakeHem"
4764: hem17 = MakeHem(doc, model, "single", "-Y", 0.001, 0.008, 0.002, 0.44)
4765: stepName = "helpers.CheckFeature"
4766: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04b"
4768: stepName = "helpers.BasePlane"
4769: plane1 = BasePlane(doc, "XY")
4770: stepName = "doc.ProfileSets.Add"
4771: ps2 = doc.ProfileSets.Add()
4772: stepName = "ps2.Profiles.Add"
4773: profile3 = ps2.Profiles.Add(plane1)
4774: stepName = "profile3.Lines2d.AddBy2Points"
4775: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4776: stepName = "profile3.Lines2d.AddBy2Points"
4777: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4778: stepName = "profile3.Lines2d.AddBy2Points"
4779: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4780: stepName = "profile3.Lines2d.AddBy2Points"
4781: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4782: stepName = "profile3.Relations2d.AddKeypoint"
4783: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4784: stepName = "profile3.Relations2d.AddKeypoint"
4785: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4786: stepName = "profile3.Relations2d.AddKeypoint"
4787: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4788: stepName = "profile3.Relations2d.AddKeypoint"
4789: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4790: stepName = "profile3.Relations2d.AddFix"
4791: profile3.Relations2d.AddFix(line4)
4792: stepName = "profile3.Relations2d.AddFix"
4793: profile3.Relations2d.AddFix(line6)
4794: stepName = "profile3.Dimensions.Constraint"
4795: profile3.Dimensions.Constraint = False
4796: stepName = "profile3.Dimensions.AddLength"
4797: dimension8 = profile3.Dimensions.AddLength(line4)
4798: stepName = "profile3.Dimensions.AddLength"
4799: dimension9 = profile3.Dimensions.AddLength(line5)
4800: stepName = "profile3.End"
4801: validation10 = profile3.[End](12)
4802: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4803: stepName = "profile3.Visible"
4804: profile3.Visible = False
4805: stepName = "doc.SetGlobalParameter"
4806: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4807: stepName = "doc.SetGlobalParameter"
4808: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4809: stepName = "doc.SetGlobalParameter"
4810: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4811: stepName = "helpers.BodyVolume"
4812: volume11 = BodyVolume(doc)
4813: stepName = "doc.Models.AddBaseTab"
4814: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4815: stepName = "helpers.CheckFeature"
4816: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4817: stepName = "helpers.EdgeAt"
4818: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4819: stepName = "helpers.FlangeDiagnostic"
4820: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4821: stepName = "helpers.BodyVolume"
4822: volume15 = BodyVolume(doc)
4823: stepName = "model.MultiEdgeFlanges.Add"
4824: array90 = TypedArray("Object", New Object() {edge12})
4825: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array90, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4826: stepName = "helpers.CheckFeature"
4827: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
4828: stepName = "helpers.BodyVolume"
4829: volume16 = BodyVolume(doc)
4830: stepName = "helpers.MakeHem"
4831: hem17 = MakeHem(doc, model, "single", "-Y", 0.0015, 0.008, 0.002, 0.44)
4832: stepName = "helpers.CheckFeature"
4833: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04c"
4835: stepName = "helpers.BasePlane"
4836: plane1 = BasePlane(doc, "XY")
4837: stepName = "doc.ProfileSets.Add"
4838: ps2 = doc.ProfileSets.Add()
4839: stepName = "ps2.Profiles.Add"
4840: profile3 = ps2.Profiles.Add(plane1)
4841: stepName = "profile3.Lines2d.AddBy2Points"
4842: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4843: stepName = "profile3.Lines2d.AddBy2Points"
4844: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4845: stepName = "profile3.Lines2d.AddBy2Points"
4846: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4847: stepName = "profile3.Lines2d.AddBy2Points"
4848: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4849: stepName = "profile3.Relations2d.AddKeypoint"
4850: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4851: stepName = "profile3.Relations2d.AddKeypoint"
4852: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4853: stepName = "profile3.Relations2d.AddKeypoint"
4854: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4855: stepName = "profile3.Relations2d.AddKeypoint"
4856: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4857: stepName = "profile3.Relations2d.AddFix"
4858: profile3.Relations2d.AddFix(line4)
4859: stepName = "profile3.Relations2d.AddFix"
4860: profile3.Relations2d.AddFix(line6)
4861: stepName = "profile3.Dimensions.Constraint"
4862: profile3.Dimensions.Constraint = False
4863: stepName = "profile3.Dimensions.AddLength"
4864: dimension8 = profile3.Dimensions.AddLength(line4)
4865: stepName = "profile3.Dimensions.AddLength"
4866: dimension9 = profile3.Dimensions.AddLength(line5)
4867: stepName = "profile3.End"
4868: validation10 = profile3.[End](12)
4869: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4870: stepName = "profile3.Visible"
4871: profile3.Visible = False
4872: stepName = "doc.SetGlobalParameter"
4873: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4874: stepName = "doc.SetGlobalParameter"
4875: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4876: stepName = "doc.SetGlobalParameter"
4877: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4878: stepName = "helpers.BodyVolume"
4879: volume11 = BodyVolume(doc)
4880: stepName = "doc.Models.AddBaseTab"
4881: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4882: stepName = "helpers.CheckFeature"
4883: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4884: stepName = "helpers.EdgeAt"
4885: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4886: stepName = "helpers.FlangeDiagnostic"
4887: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4888: stepName = "helpers.BodyVolume"
4889: volume15 = BodyVolume(doc)
4890: stepName = "model.MultiEdgeFlanges.Add"
4891: array91 = TypedArray("Object", New Object() {edge12})
4892: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array91, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4893: stepName = "helpers.CheckFeature"
4894: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
4895: stepName = "helpers.BodyVolume"
4896: volume16 = BodyVolume(doc)
4897: stepName = "helpers.MakeHem"
4898: hem17 = MakeHem(doc, model, "double", "-Y", -1.0, -1.0, 0.002, 0.44)
4899: stepName = "helpers.CheckFeature"
4900: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04d"
4902: stepName = "helpers.BasePlane"
4903: plane1 = BasePlane(doc, "XY")
4904: stepName = "doc.ProfileSets.Add"
4905: ps2 = doc.ProfileSets.Add()
4906: stepName = "ps2.Profiles.Add"
4907: profile3 = ps2.Profiles.Add(plane1)
4908: stepName = "profile3.Lines2d.AddBy2Points"
4909: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4910: stepName = "profile3.Lines2d.AddBy2Points"
4911: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4912: stepName = "profile3.Lines2d.AddBy2Points"
4913: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4914: stepName = "profile3.Lines2d.AddBy2Points"
4915: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4916: stepName = "profile3.Relations2d.AddKeypoint"
4917: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4918: stepName = "profile3.Relations2d.AddKeypoint"
4919: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4920: stepName = "profile3.Relations2d.AddKeypoint"
4921: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4922: stepName = "profile3.Relations2d.AddKeypoint"
4923: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4924: stepName = "profile3.Relations2d.AddFix"
4925: profile3.Relations2d.AddFix(line4)
4926: stepName = "profile3.Relations2d.AddFix"
4927: profile3.Relations2d.AddFix(line6)
4928: stepName = "profile3.Dimensions.Constraint"
4929: profile3.Dimensions.Constraint = False
4930: stepName = "profile3.Dimensions.AddLength"
4931: dimension8 = profile3.Dimensions.AddLength(line4)
4932: stepName = "profile3.Dimensions.AddLength"
4933: dimension9 = profile3.Dimensions.AddLength(line5)
4934: stepName = "profile3.End"
4935: validation10 = profile3.[End](12)
4936: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4937: stepName = "profile3.Visible"
4938: profile3.Visible = False
4939: stepName = "doc.SetGlobalParameter"
4940: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4941: stepName = "doc.SetGlobalParameter"
4942: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4943: stepName = "doc.SetGlobalParameter"
4944: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4945: stepName = "helpers.BodyVolume"
4946: volume11 = BodyVolume(doc)
4947: stepName = "doc.Models.AddBaseTab"
4948: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4949: stepName = "helpers.CheckFeature"
4950: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4951: stepName = "helpers.EdgeAt"
4952: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4953: stepName = "helpers.FlangeDiagnostic"
4954: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4955: stepName = "helpers.BodyVolume"
4956: volume15 = BodyVolume(doc)
4957: stepName = "model.MultiEdgeFlanges.Add"
4958: array92 = TypedArray("Object", New Object() {edge12})
4959: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array92, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4960: stepName = "helpers.CheckFeature"
4961: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
4962: stepName = "helpers.BodyVolume"
4963: volume16 = BodyVolume(doc)
4964: stepName = "helpers.MakeHem"
4965: hem17 = MakeHem(doc, model, "teardrop", "-Y", -1.0, -1.0, 0.002, 0.44)
4966: stepName = "helpers.CheckFeature"
4967: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04e"
4969: stepName = "helpers.BasePlane"
4970: plane1 = BasePlane(doc, "XY")
4971: stepName = "doc.ProfileSets.Add"
4972: ps2 = doc.ProfileSets.Add()
4973: stepName = "ps2.Profiles.Add"
4974: profile3 = ps2.Profiles.Add(plane1)
4975: stepName = "profile3.Lines2d.AddBy2Points"
4976: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4977: stepName = "profile3.Lines2d.AddBy2Points"
4978: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4979: stepName = "profile3.Lines2d.AddBy2Points"
4980: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4981: stepName = "profile3.Lines2d.AddBy2Points"
4982: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4983: stepName = "profile3.Relations2d.AddKeypoint"
4984: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4985: stepName = "profile3.Relations2d.AddKeypoint"
4986: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4987: stepName = "profile3.Relations2d.AddKeypoint"
4988: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4989: stepName = "profile3.Relations2d.AddKeypoint"
4990: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4991: stepName = "profile3.Relations2d.AddFix"
4992: profile3.Relations2d.AddFix(line4)
4993: stepName = "profile3.Relations2d.AddFix"
4994: profile3.Relations2d.AddFix(line6)
4995: stepName = "profile3.Dimensions.Constraint"
4996: profile3.Dimensions.Constraint = False
4997: stepName = "profile3.Dimensions.AddLength"
4998: dimension8 = profile3.Dimensions.AddLength(line4)
4999: stepName = "profile3.Dimensions.AddLength"
5000: dimension9 = profile3.Dimensions.AddLength(line5)
5001: stepName = "profile3.End"
5002: validation10 = profile3.[End](12)
5003: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5004: stepName = "profile3.Visible"
5005: profile3.Visible = False
5006: stepName = "doc.SetGlobalParameter"
5007: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5008: stepName = "doc.SetGlobalParameter"
5009: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5010: stepName = "doc.SetGlobalParameter"
5011: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5012: stepName = "helpers.BodyVolume"
5013: volume11 = BodyVolume(doc)
5014: stepName = "doc.Models.AddBaseTab"
5015: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5016: stepName = "helpers.CheckFeature"
5017: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5018: stepName = "helpers.EdgeAt"
5019: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5020: stepName = "helpers.FlangeDiagnostic"
5021: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5022: stepName = "helpers.BodyVolume"
5023: volume15 = BodyVolume(doc)
5024: stepName = "model.MultiEdgeFlanges.Add"
5025: array93 = TypedArray("Object", New Object() {edge12})
5026: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array93, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5027: stepName = "helpers.CheckFeature"
5028: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5029: stepName = "helpers.BodyVolume"
5030: volume16 = BodyVolume(doc)
5031: stepName = "helpers.MakeHem"
5032: hem17 = MakeHem(doc, model, "rolled", "-Y", -1.0, -1.0, 0.002, 0.44)
5033: stepName = "helpers.CheckFeature"
5034: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04f"
5036: stepName = "helpers.BasePlane"
5037: plane1 = BasePlane(doc, "XY")
5038: stepName = "doc.ProfileSets.Add"
5039: ps2 = doc.ProfileSets.Add()
5040: stepName = "ps2.Profiles.Add"
5041: profile3 = ps2.Profiles.Add(plane1)
5042: stepName = "profile3.Lines2d.AddBy2Points"
5043: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5044: stepName = "profile3.Lines2d.AddBy2Points"
5045: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5046: stepName = "profile3.Lines2d.AddBy2Points"
5047: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5048: stepName = "profile3.Lines2d.AddBy2Points"
5049: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5050: stepName = "profile3.Relations2d.AddKeypoint"
5051: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5052: stepName = "profile3.Relations2d.AddKeypoint"
5053: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5054: stepName = "profile3.Relations2d.AddKeypoint"
5055: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5056: stepName = "profile3.Relations2d.AddKeypoint"
5057: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5058: stepName = "profile3.Relations2d.AddFix"
5059: profile3.Relations2d.AddFix(line4)
5060: stepName = "profile3.Relations2d.AddFix"
5061: profile3.Relations2d.AddFix(line6)
5062: stepName = "profile3.Dimensions.Constraint"
5063: profile3.Dimensions.Constraint = False
5064: stepName = "profile3.Dimensions.AddLength"
5065: dimension8 = profile3.Dimensions.AddLength(line4)
5066: stepName = "profile3.Dimensions.AddLength"
5067: dimension9 = profile3.Dimensions.AddLength(line5)
5068: stepName = "profile3.End"
5069: validation10 = profile3.[End](12)
5070: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5071: stepName = "profile3.Visible"
5072: profile3.Visible = False
5073: stepName = "doc.SetGlobalParameter"
5074: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5075: stepName = "doc.SetGlobalParameter"
5076: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5077: stepName = "doc.SetGlobalParameter"
5078: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5079: stepName = "helpers.BodyVolume"
5080: volume11 = BodyVolume(doc)
5081: stepName = "doc.Models.AddBaseTab"
5082: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5083: stepName = "helpers.CheckFeature"
5084: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5085: stepName = "helpers.EdgeAt"
5086: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5087: stepName = "helpers.FlangeDiagnostic"
5088: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5089: stepName = "helpers.BodyVolume"
5090: volume15 = BodyVolume(doc)
5091: stepName = "model.MultiEdgeFlanges.Add"
5092: array94 = TypedArray("Object", New Object() {edge12})
5093: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array94, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5094: stepName = "helpers.CheckFeature"
5095: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5096: stepName = "helpers.BodyVolume"
5097: volume16 = BodyVolume(doc)
5098: stepName = "helpers.MakeHem"
5099: hem17 = MakeHem(doc, model, "single", "+Y", 0.001, 0.008, 0.002, 0.44)
5100: stepName = "helpers.CheckFeature"
5101: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04g"
5103: stepName = "helpers.BasePlane"
5104: plane1 = BasePlane(doc, "XY")
5105: stepName = "doc.ProfileSets.Add"
5106: ps2 = doc.ProfileSets.Add()
5107: stepName = "ps2.Profiles.Add"
5108: profile3 = ps2.Profiles.Add(plane1)
5109: stepName = "profile3.Lines2d.AddBy2Points"
5110: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5111: stepName = "profile3.Lines2d.AddBy2Points"
5112: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5113: stepName = "profile3.Lines2d.AddBy2Points"
5114: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5115: stepName = "profile3.Lines2d.AddBy2Points"
5116: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5117: stepName = "profile3.Relations2d.AddKeypoint"
5118: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5119: stepName = "profile3.Relations2d.AddKeypoint"
5120: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5121: stepName = "profile3.Relations2d.AddKeypoint"
5122: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5123: stepName = "profile3.Relations2d.AddKeypoint"
5124: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5125: stepName = "profile3.Relations2d.AddFix"
5126: profile3.Relations2d.AddFix(line4)
5127: stepName = "profile3.Relations2d.AddFix"
5128: profile3.Relations2d.AddFix(line6)
5129: stepName = "profile3.Dimensions.Constraint"
5130: profile3.Dimensions.Constraint = False
5131: stepName = "profile3.Dimensions.AddLength"
5132: dimension8 = profile3.Dimensions.AddLength(line4)
5133: stepName = "profile3.Dimensions.AddLength"
5134: dimension9 = profile3.Dimensions.AddLength(line5)
5135: stepName = "profile3.End"
5136: validation10 = profile3.[End](12)
5137: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5138: stepName = "profile3.Visible"
5139: profile3.Visible = False
5140: stepName = "doc.SetGlobalParameter"
5141: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5142: stepName = "doc.SetGlobalParameter"
5143: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5144: stepName = "doc.SetGlobalParameter"
5145: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5146: stepName = "helpers.BodyVolume"
5147: volume11 = BodyVolume(doc)
5148: stepName = "doc.Models.AddBaseTab"
5149: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5150: stepName = "helpers.CheckFeature"
5151: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5152: stepName = "helpers.EdgeAt"
5153: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5154: stepName = "helpers.FlangeDiagnostic"
5155: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5156: stepName = "helpers.BodyVolume"
5157: volume15 = BodyVolume(doc)
5158: stepName = "model.MultiEdgeFlanges.Add"
5159: array95 = TypedArray("Object", New Object() {edge12})
5160: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array95, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5161: stepName = "helpers.CheckFeature"
5162: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5163: stepName = "helpers.BodyVolume"
5164: volume16 = BodyVolume(doc)
5165: stepName = "helpers.MakeHem"
5166: hem17 = MakeHem(doc, model, "single", "-Y", 0.001, 0.012, 0.002, 0.44)
5167: stepName = "helpers.CheckFeature"
5168: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S05a"
5170: stepName = "helpers.BasePlane"
5171: plane1 = BasePlane(doc, "XY")
5172: stepName = "doc.ProfileSets.Add"
5173: ps2 = doc.ProfileSets.Add()
5174: stepName = "ps2.Profiles.Add"
5175: profile3 = ps2.Profiles.Add(plane1)
5176: stepName = "profile3.Lines2d.AddBy2Points"
5177: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5178: stepName = "profile3.Lines2d.AddBy2Points"
5179: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5180: stepName = "profile3.Lines2d.AddBy2Points"
5181: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5182: stepName = "profile3.Lines2d.AddBy2Points"
5183: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5184: stepName = "profile3.Relations2d.AddKeypoint"
5185: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5186: stepName = "profile3.Relations2d.AddKeypoint"
5187: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5188: stepName = "profile3.Relations2d.AddKeypoint"
5189: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5190: stepName = "profile3.Relations2d.AddKeypoint"
5191: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5192: stepName = "profile3.Relations2d.AddFix"
5193: profile3.Relations2d.AddFix(line4)
5194: stepName = "profile3.Relations2d.AddFix"
5195: profile3.Relations2d.AddFix(line6)
5196: stepName = "profile3.Dimensions.Constraint"
5197: profile3.Dimensions.Constraint = False
5198: stepName = "profile3.Dimensions.AddLength"
5199: dimension8 = profile3.Dimensions.AddLength(line4)
5200: stepName = "profile3.Dimensions.AddLength"
5201: dimension9 = profile3.Dimensions.AddLength(line5)
5202: stepName = "profile3.End"
5203: validation10 = profile3.[End](12)
5204: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5205: stepName = "profile3.Visible"
5206: profile3.Visible = False
5207: stepName = "doc.SetGlobalParameter"
5208: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5209: stepName = "doc.SetGlobalParameter"
5210: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5211: stepName = "doc.SetGlobalParameter"
5212: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5213: stepName = "helpers.BodyVolume"
5214: volume11 = BodyVolume(doc)
5215: stepName = "doc.Models.AddBaseTab"
5216: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5217: stepName = "helpers.CheckFeature"
5218: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5219: stepName = "helpers.BodyVolume"
5220: volume12 = BodyVolume(doc)
5221: stepName = "helpers.MultiFlange"
5222: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
5223: stepName = "helpers.CheckFeature"
5224: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
5225: stepName = "helpers.MakeFlatPattern"
5226: MakeFlatPattern(doc, model)
            Case "S06a"
5228: stepName = "helpers.BasePlane"
5229: plane1 = BasePlane(doc, "XY")
5230: stepName = "doc.ProfileSets.Add"
5231: ps2 = doc.ProfileSets.Add()
5232: stepName = "ps2.Profiles.Add"
5233: profile3 = ps2.Profiles.Add(plane1)
5234: stepName = "profile3.Lines2d.AddBy2Points"
5235: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5236: stepName = "profile3.Lines2d.AddBy2Points"
5237: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5238: stepName = "profile3.Lines2d.AddBy2Points"
5239: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5240: stepName = "profile3.Lines2d.AddBy2Points"
5241: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5242: stepName = "profile3.Relations2d.AddKeypoint"
5243: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5244: stepName = "profile3.Relations2d.AddKeypoint"
5245: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5246: stepName = "profile3.Relations2d.AddKeypoint"
5247: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5248: stepName = "profile3.Relations2d.AddKeypoint"
5249: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5250: stepName = "profile3.Relations2d.AddFix"
5251: profile3.Relations2d.AddFix(line4)
5252: stepName = "profile3.Relations2d.AddFix"
5253: profile3.Relations2d.AddFix(line6)
5254: stepName = "profile3.Dimensions.Constraint"
5255: profile3.Dimensions.Constraint = False
5256: stepName = "profile3.Dimensions.AddLength"
5257: dimension8 = profile3.Dimensions.AddLength(line4)
5258: stepName = "profile3.Dimensions.AddLength"
5259: dimension9 = profile3.Dimensions.AddLength(line5)
5260: stepName = "profile3.End"
5261: validation10 = profile3.[End](12)
5262: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5263: stepName = "profile3.Visible"
5264: profile3.Visible = False
5265: stepName = "doc.SetGlobalParameter"
5266: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5267: stepName = "doc.SetGlobalParameter"
5268: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5269: stepName = "doc.SetGlobalParameter"
5270: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5271: stepName = "helpers.BodyVolume"
5272: volume11 = BodyVolume(doc)
5273: stepName = "doc.Models.AddBaseTab"
5274: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5275: stepName = "helpers.CheckFeature"
5276: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5277: stepName = "helpers.EdgeAt"
5278: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5279: stepName = "helpers.FlangeDiagnostic"
5280: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5281: stepName = "helpers.BodyVolume"
5282: volume15 = BodyVolume(doc)
5283: stepName = "model.MultiEdgeFlanges.Add"
5284: array96 = TypedArray("Object", New Object() {edge12})
5285: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array96, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), ApiConstant("FlangeFeatureConstants", "seFlangeBendReliefRound"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5286: stepName = "helpers.CheckFeature"
5287: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5288: stepName = "helpers.FlangeRelief"
5289: FlangeRelief(flange14, "round", 0.003, -1.0)
            Case "S06b"
5291: stepName = "helpers.BasePlane"
5292: plane1 = BasePlane(doc, "XY")
5293: stepName = "doc.ProfileSets.Add"
5294: ps2 = doc.ProfileSets.Add()
5295: stepName = "ps2.Profiles.Add"
5296: profile3 = ps2.Profiles.Add(plane1)
5297: stepName = "profile3.Lines2d.AddBy2Points"
5298: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5299: stepName = "profile3.Lines2d.AddBy2Points"
5300: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5301: stepName = "profile3.Lines2d.AddBy2Points"
5302: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5303: stepName = "profile3.Lines2d.AddBy2Points"
5304: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5305: stepName = "profile3.Relations2d.AddKeypoint"
5306: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5307: stepName = "profile3.Relations2d.AddKeypoint"
5308: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5309: stepName = "profile3.Relations2d.AddKeypoint"
5310: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5311: stepName = "profile3.Relations2d.AddKeypoint"
5312: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5313: stepName = "profile3.Relations2d.AddFix"
5314: profile3.Relations2d.AddFix(line4)
5315: stepName = "profile3.Relations2d.AddFix"
5316: profile3.Relations2d.AddFix(line6)
5317: stepName = "profile3.Dimensions.Constraint"
5318: profile3.Dimensions.Constraint = False
5319: stepName = "profile3.Dimensions.AddLength"
5320: dimension8 = profile3.Dimensions.AddLength(line4)
5321: stepName = "profile3.Dimensions.AddLength"
5322: dimension9 = profile3.Dimensions.AddLength(line5)
5323: stepName = "profile3.End"
5324: validation10 = profile3.[End](12)
5325: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5326: stepName = "profile3.Visible"
5327: profile3.Visible = False
5328: stepName = "doc.SetGlobalParameter"
5329: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5330: stepName = "doc.SetGlobalParameter"
5331: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5332: stepName = "doc.SetGlobalParameter"
5333: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5334: stepName = "helpers.BodyVolume"
5335: volume11 = BodyVolume(doc)
5336: stepName = "doc.Models.AddBaseTab"
5337: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5338: stepName = "helpers.CheckFeature"
5339: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5340: stepName = "helpers.EdgeAt"
5341: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5342: stepName = "helpers.FlangeDiagnostic"
5343: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5344: stepName = "helpers.BodyVolume"
5345: volume15 = BodyVolume(doc)
5346: stepName = "model.MultiEdgeFlanges.Add"
5347: array97 = TypedArray("Object", New Object() {edge12})
5348: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array97, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5349: stepName = "helpers.CheckFeature"
5350: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5351: stepName = "helpers.FlangeRelief"
5352: FlangeRelief(flange14, "straight", 0.003, -1.0)
            Case "S06c"
5354: stepName = "helpers.BasePlane"
5355: plane1 = BasePlane(doc, "XY")
5356: stepName = "doc.ProfileSets.Add"
5357: ps2 = doc.ProfileSets.Add()
5358: stepName = "ps2.Profiles.Add"
5359: profile3 = ps2.Profiles.Add(plane1)
5360: stepName = "profile3.Lines2d.AddBy2Points"
5361: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5362: stepName = "profile3.Lines2d.AddBy2Points"
5363: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5364: stepName = "profile3.Lines2d.AddBy2Points"
5365: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5366: stepName = "profile3.Lines2d.AddBy2Points"
5367: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5368: stepName = "profile3.Relations2d.AddKeypoint"
5369: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5370: stepName = "profile3.Relations2d.AddKeypoint"
5371: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5372: stepName = "profile3.Relations2d.AddKeypoint"
5373: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5374: stepName = "profile3.Relations2d.AddKeypoint"
5375: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5376: stepName = "profile3.Relations2d.AddFix"
5377: profile3.Relations2d.AddFix(line4)
5378: stepName = "profile3.Relations2d.AddFix"
5379: profile3.Relations2d.AddFix(line6)
5380: stepName = "profile3.Dimensions.Constraint"
5381: profile3.Dimensions.Constraint = False
5382: stepName = "profile3.Dimensions.AddLength"
5383: dimension8 = profile3.Dimensions.AddLength(line4)
5384: stepName = "profile3.Dimensions.AddLength"
5385: dimension9 = profile3.Dimensions.AddLength(line5)
5386: stepName = "profile3.End"
5387: validation10 = profile3.[End](12)
5388: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5389: stepName = "profile3.Visible"
5390: profile3.Visible = False
5391: stepName = "doc.SetGlobalParameter"
5392: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5393: stepName = "doc.SetGlobalParameter"
5394: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5395: stepName = "doc.SetGlobalParameter"
5396: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5397: stepName = "helpers.BodyVolume"
5398: volume11 = BodyVolume(doc)
5399: stepName = "doc.Models.AddBaseTab"
5400: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5401: stepName = "helpers.CheckFeature"
5402: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5403: stepName = "helpers.EdgeAt"
5404: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5405: stepName = "helpers.FlangeDiagnostic"
5406: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5407: stepName = "helpers.BodyVolume"
5408: volume15 = BodyVolume(doc)
5409: stepName = "model.MultiEdgeFlanges.Add"
5410: array98 = TypedArray("Object", New Object() {edge12})
5411: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array98, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5412: stepName = "helpers.CheckFeature"
5413: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5414: stepName = "helpers.FlangeRelief"
5415: FlangeRelief(flange14, "default", 0.003, -1.0)
            Case "S06d"
5417: stepName = "helpers.BasePlane"
5418: plane1 = BasePlane(doc, "XY")
5419: stepName = "doc.ProfileSets.Add"
5420: ps2 = doc.ProfileSets.Add()
5421: stepName = "ps2.Profiles.Add"
5422: profile3 = ps2.Profiles.Add(plane1)
5423: stepName = "profile3.Lines2d.AddBy2Points"
5424: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5425: stepName = "profile3.Lines2d.AddBy2Points"
5426: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5427: stepName = "profile3.Lines2d.AddBy2Points"
5428: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5429: stepName = "profile3.Lines2d.AddBy2Points"
5430: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5431: stepName = "profile3.Relations2d.AddKeypoint"
5432: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5433: stepName = "profile3.Relations2d.AddKeypoint"
5434: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5435: stepName = "profile3.Relations2d.AddKeypoint"
5436: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5437: stepName = "profile3.Relations2d.AddKeypoint"
5438: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5439: stepName = "profile3.Relations2d.AddFix"
5440: profile3.Relations2d.AddFix(line4)
5441: stepName = "profile3.Relations2d.AddFix"
5442: profile3.Relations2d.AddFix(line6)
5443: stepName = "profile3.Dimensions.Constraint"
5444: profile3.Dimensions.Constraint = False
5445: stepName = "profile3.Dimensions.AddLength"
5446: dimension8 = profile3.Dimensions.AddLength(line4)
5447: stepName = "profile3.Dimensions.AddLength"
5448: dimension9 = profile3.Dimensions.AddLength(line5)
5449: stepName = "profile3.End"
5450: validation10 = profile3.[End](12)
5451: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5452: stepName = "profile3.Visible"
5453: profile3.Visible = False
5454: stepName = "doc.SetGlobalParameter"
5455: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5456: stepName = "doc.SetGlobalParameter"
5457: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5458: stepName = "doc.SetGlobalParameter"
5459: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5460: stepName = "helpers.BodyVolume"
5461: volume11 = BodyVolume(doc)
5462: stepName = "doc.Models.AddBaseTab"
5463: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5464: stepName = "helpers.CheckFeature"
5465: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5466: stepName = "helpers.EdgeAt"
5467: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5468: stepName = "helpers.FlangeDiagnostic"
5469: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5470: stepName = "helpers.BodyVolume"
5471: volume15 = BodyVolume(doc)
5472: stepName = "model.MultiEdgeFlanges.Add"
5473: array99 = TypedArray("Object", New Object() {edge12})
5474: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array99, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), ApiConstant("FlangeFeatureConstants", "seFlangeBendReliefRound"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5475: stepName = "helpers.CheckFeature"
5476: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5477: stepName = "helpers.FlangeRelief"
5478: FlangeRelief(flange14, "round", -1.0, -1.0)
            Case "S07a"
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
5530: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
5531: stepName = "helpers.BodyVolume"
5532: volume14 = BodyVolume(doc)
5533: stepName = "model.Rounds.Add"
5534: array100 = TypedArray("Edge", New Object() {edge12})
5535: array101 = TypedArray("Double", New Object() {0.003})
5536: round13 = model.Rounds.Add(1, array100, array101)
5537: stepName = "helpers.CheckFeature"
5538: CheckFeature(doc, round13, volume14, "change", "model.Rounds.Add", False)
            Case "S07b"
5540: stepName = "helpers.BasePlane"
5541: plane1 = BasePlane(doc, "XY")
5542: stepName = "doc.ProfileSets.Add"
5543: ps2 = doc.ProfileSets.Add()
5544: stepName = "ps2.Profiles.Add"
5545: profile3 = ps2.Profiles.Add(plane1)
5546: stepName = "profile3.Lines2d.AddBy2Points"
5547: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5548: stepName = "profile3.Lines2d.AddBy2Points"
5549: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5550: stepName = "profile3.Lines2d.AddBy2Points"
5551: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5552: stepName = "profile3.Lines2d.AddBy2Points"
5553: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5554: stepName = "profile3.Relations2d.AddKeypoint"
5555: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5556: stepName = "profile3.Relations2d.AddKeypoint"
5557: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5558: stepName = "profile3.Relations2d.AddKeypoint"
5559: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5560: stepName = "profile3.Relations2d.AddKeypoint"
5561: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5562: stepName = "profile3.Relations2d.AddFix"
5563: profile3.Relations2d.AddFix(line4)
5564: stepName = "profile3.Relations2d.AddFix"
5565: profile3.Relations2d.AddFix(line6)
5566: stepName = "profile3.Dimensions.Constraint"
5567: profile3.Dimensions.Constraint = False
5568: stepName = "profile3.Dimensions.AddLength"
5569: dimension8 = profile3.Dimensions.AddLength(line4)
5570: stepName = "profile3.Dimensions.AddLength"
5571: dimension9 = profile3.Dimensions.AddLength(line5)
5572: stepName = "profile3.End"
5573: validation10 = profile3.[End](12)
5574: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5575: stepName = "profile3.Visible"
5576: profile3.Visible = False
5577: stepName = "doc.SetGlobalParameter"
5578: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5579: stepName = "doc.SetGlobalParameter"
5580: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5581: stepName = "doc.SetGlobalParameter"
5582: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5583: stepName = "helpers.BodyVolume"
5584: volume11 = BodyVolume(doc)
5585: stepName = "doc.Models.AddBaseTab"
5586: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5587: stepName = "helpers.CheckFeature"
5588: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5589: stepName = "helpers.EdgeAt"
5590: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
5591: stepName = "helpers.BodyVolume"
5592: volume14 = BodyVolume(doc)
5593: stepName = "model.Rounds.Add"
5594: array102 = TypedArray("Edge", New Object() {edge12})
5595: array103 = TypedArray("Double", New Object() {0.005})
5596: round13 = model.Rounds.Add(1, array102, array103)
5597: stepName = "helpers.CheckFeature"
5598: CheckFeature(doc, round13, volume14, "change", "model.Rounds.Add", False)
            Case "S07c"
5600: stepName = "helpers.BasePlane"
5601: plane1 = BasePlane(doc, "XY")
5602: stepName = "doc.ProfileSets.Add"
5603: ps2 = doc.ProfileSets.Add()
5604: stepName = "ps2.Profiles.Add"
5605: profile3 = ps2.Profiles.Add(plane1)
5606: stepName = "profile3.Lines2d.AddBy2Points"
5607: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5608: stepName = "profile3.Lines2d.AddBy2Points"
5609: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5610: stepName = "profile3.Lines2d.AddBy2Points"
5611: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5612: stepName = "profile3.Lines2d.AddBy2Points"
5613: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5614: stepName = "profile3.Relations2d.AddKeypoint"
5615: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5616: stepName = "profile3.Relations2d.AddKeypoint"
5617: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5618: stepName = "profile3.Relations2d.AddKeypoint"
5619: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5620: stepName = "profile3.Relations2d.AddKeypoint"
5621: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5622: stepName = "profile3.Relations2d.AddFix"
5623: profile3.Relations2d.AddFix(line4)
5624: stepName = "profile3.Relations2d.AddFix"
5625: profile3.Relations2d.AddFix(line6)
5626: stepName = "profile3.Dimensions.Constraint"
5627: profile3.Dimensions.Constraint = False
5628: stepName = "profile3.Dimensions.AddLength"
5629: dimension8 = profile3.Dimensions.AddLength(line4)
5630: stepName = "profile3.Dimensions.AddLength"
5631: dimension9 = profile3.Dimensions.AddLength(line5)
5632: stepName = "profile3.End"
5633: validation10 = profile3.[End](12)
5634: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5635: stepName = "profile3.Visible"
5636: profile3.Visible = False
5637: stepName = "doc.SetGlobalParameter"
5638: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5639: stepName = "doc.SetGlobalParameter"
5640: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5641: stepName = "doc.SetGlobalParameter"
5642: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5643: stepName = "helpers.BodyVolume"
5644: volume11 = BodyVolume(doc)
5645: stepName = "doc.Models.AddBaseTab"
5646: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5647: stepName = "helpers.CheckFeature"
5648: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5649: stepName = "helpers.EdgeAt"
5650: edge12 = EdgeAt(model, 0.0, 0.0, 0.001, 2)
5651: stepName = "helpers.EdgeAt"
5652: edge13 = EdgeAt(model, 0.1, 0.0, 0.001, 2)
5653: stepName = "helpers.EdgeAt"
5654: edge14 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
5655: stepName = "helpers.EdgeAt"
5656: edge15 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
5657: stepName = "helpers.BodyVolume"
5658: volume17 = BodyVolume(doc)
5659: stepName = "model.Rounds.Add"
5660: array104 = TypedArray("Edge", New Object() {edge12, edge13, edge14, edge15})
5661: array105 = TypedArray("Double", New Object() {0.003, 0.003, 0.003, 0.003})
5662: round16 = model.Rounds.Add(4, array104, array105)
5663: stepName = "helpers.CheckFeature"
5664: CheckFeature(doc, round16, volume17, "change", "model.Rounds.Add", False)
            Case "S13a"
5666: stepName = "helpers.BasePlane"
5667: plane1 = BasePlane(doc, "XY")
5668: stepName = "doc.ProfileSets.Add"
5669: ps2 = doc.ProfileSets.Add()
5670: stepName = "ps2.Profiles.Add"
5671: profile3 = ps2.Profiles.Add(plane1)
5672: stepName = "profile3.Lines2d.AddBy2Points"
5673: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5674: stepName = "profile3.Lines2d.AddBy2Points"
5675: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5676: stepName = "profile3.Lines2d.AddBy2Points"
5677: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5678: stepName = "profile3.Lines2d.AddBy2Points"
5679: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5680: stepName = "profile3.Relations2d.AddKeypoint"
5681: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5682: stepName = "profile3.Relations2d.AddKeypoint"
5683: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5684: stepName = "profile3.Relations2d.AddKeypoint"
5685: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5686: stepName = "profile3.Relations2d.AddKeypoint"
5687: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5688: stepName = "profile3.Relations2d.AddFix"
5689: profile3.Relations2d.AddFix(line4)
5690: stepName = "profile3.Relations2d.AddFix"
5691: profile3.Relations2d.AddFix(line6)
5692: stepName = "profile3.Dimensions.Constraint"
5693: profile3.Dimensions.Constraint = False
5694: stepName = "profile3.Dimensions.AddLength"
5695: dimension8 = profile3.Dimensions.AddLength(line4)
5696: stepName = "profile3.Dimensions.AddLength"
5697: dimension9 = profile3.Dimensions.AddLength(line5)
5698: stepName = "profile3.End"
5699: validation10 = profile3.[End](12)
5700: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5701: stepName = "profile3.Visible"
5702: profile3.Visible = False
5703: stepName = "doc.SetGlobalParameter"
5704: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5705: stepName = "doc.SetGlobalParameter"
5706: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5707: stepName = "doc.SetGlobalParameter"
5708: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5709: stepName = "helpers.BodyVolume"
5710: volume11 = BodyVolume(doc)
5711: stepName = "doc.Models.AddBaseTab"
5712: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5713: stepName = "helpers.CheckFeature"
5714: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5715: stepName = "helpers.FaceAt"
5716: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
5717: stepName = "doc.RefPlanes.AddParallelByDistance"
5718: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
5719: stepName = "doc.ProfileSets.Add"
5720: ps14 = doc.ProfileSets.Add()
5721: stepName = "ps14.Profiles.Add"
5722: profile15 = ps14.Profiles.Add(plane13)
5723: stepName = "profile15.Holes2d.Add"
5724: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
5725: stepName = "profile15.End"
5726: validation17 = profile15.[End](1)
5727: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
5728: stepName = "profile15.Visible"
5729: profile15.Visible = False
5730: stepName = "doc.HoleDataCollection.Add"
5731: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
5732: stepName = "helpers.BodyVolume"
5733: volume20 = BodyVolume(doc)
5734: stepName = "model.Holes.AddThroughAll"
5735: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
5736: stepName = "helpers.CheckFeature"
5737: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
            Case "S13b"
5739: stepName = "helpers.BasePlane"
5740: plane1 = BasePlane(doc, "XY")
5741: stepName = "doc.ProfileSets.Add"
5742: ps2 = doc.ProfileSets.Add()
5743: stepName = "ps2.Profiles.Add"
5744: profile3 = ps2.Profiles.Add(plane1)
5745: stepName = "profile3.Lines2d.AddBy2Points"
5746: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5747: stepName = "profile3.Lines2d.AddBy2Points"
5748: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5749: stepName = "profile3.Lines2d.AddBy2Points"
5750: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5751: stepName = "profile3.Lines2d.AddBy2Points"
5752: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5753: stepName = "profile3.Relations2d.AddKeypoint"
5754: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5755: stepName = "profile3.Relations2d.AddKeypoint"
5756: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5757: stepName = "profile3.Relations2d.AddKeypoint"
5758: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5759: stepName = "profile3.Relations2d.AddKeypoint"
5760: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5761: stepName = "profile3.Relations2d.AddFix"
5762: profile3.Relations2d.AddFix(line4)
5763: stepName = "profile3.Relations2d.AddFix"
5764: profile3.Relations2d.AddFix(line6)
5765: stepName = "profile3.Dimensions.Constraint"
5766: profile3.Dimensions.Constraint = False
5767: stepName = "profile3.Dimensions.AddLength"
5768: dimension8 = profile3.Dimensions.AddLength(line4)
5769: stepName = "profile3.Dimensions.AddLength"
5770: dimension9 = profile3.Dimensions.AddLength(line5)
5771: stepName = "profile3.End"
5772: validation10 = profile3.[End](12)
5773: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5774: stepName = "profile3.Visible"
5775: profile3.Visible = False
5776: stepName = "doc.SetGlobalParameter"
5777: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5778: stepName = "doc.SetGlobalParameter"
5779: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5780: stepName = "doc.SetGlobalParameter"
5781: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5782: stepName = "helpers.BodyVolume"
5783: volume11 = BodyVolume(doc)
5784: stepName = "doc.Models.AddBaseTab"
5785: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5786: stepName = "helpers.CheckFeature"
5787: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5788: stepName = "helpers.FaceAt"
5789: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
5790: stepName = "doc.RefPlanes.AddParallelByDistance"
5791: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
5792: stepName = "doc.ProfileSets.Add"
5793: ps14 = doc.ProfileSets.Add()
5794: stepName = "ps14.Profiles.Add"
5795: profile15 = ps14.Profiles.Add(plane13)
5796: stepName = "profile15.Holes2d.Add"
5797: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
5798: stepName = "profile15.End"
5799: validation17 = profile15.[End](1)
5800: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
5801: stepName = "profile15.Visible"
5802: profile15.Visible = False
5803: stepName = "doc.HoleDataCollection.Add"
5804: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
5805: stepName = "helpers.BodyVolume"
5806: volume20 = BodyVolume(doc)
5807: stepName = "model.Holes.AddThroughAll"
5808: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
5809: stepName = "helpers.CheckFeature"
5810: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
5811: stepName = "helpers.BasePlane"
5812: plane21 = BasePlane(doc, "XY")
5813: stepName = "helpers.BodyVolume"
5814: volume23 = BodyVolume(doc)
5815: stepName = "model.Patterns.AddByRectangular"
5816: array106 = TypedArray("Hole", New Object() {hole19})
5817: pattern22 = model.Patterns.AddByRectangular(1, array106, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
5818: stepName = "helpers.CheckFeature"
5819: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
            Case "S13c"
5821: stepName = "helpers.BasePlane"
5822: plane1 = BasePlane(doc, "XY")
5823: stepName = "doc.ProfileSets.Add"
5824: ps2 = doc.ProfileSets.Add()
5825: stepName = "ps2.Profiles.Add"
5826: profile3 = ps2.Profiles.Add(plane1)
5827: stepName = "profile3.Lines2d.AddBy2Points"
5828: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5829: stepName = "profile3.Lines2d.AddBy2Points"
5830: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5831: stepName = "profile3.Lines2d.AddBy2Points"
5832: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5833: stepName = "profile3.Lines2d.AddBy2Points"
5834: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5835: stepName = "profile3.Relations2d.AddKeypoint"
5836: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5837: stepName = "profile3.Relations2d.AddKeypoint"
5838: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5839: stepName = "profile3.Relations2d.AddKeypoint"
5840: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5841: stepName = "profile3.Relations2d.AddKeypoint"
5842: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5843: stepName = "profile3.Relations2d.AddFix"
5844: profile3.Relations2d.AddFix(line4)
5845: stepName = "profile3.Relations2d.AddFix"
5846: profile3.Relations2d.AddFix(line6)
5847: stepName = "profile3.Dimensions.Constraint"
5848: profile3.Dimensions.Constraint = False
5849: stepName = "profile3.Dimensions.AddLength"
5850: dimension8 = profile3.Dimensions.AddLength(line4)
5851: stepName = "profile3.Dimensions.AddLength"
5852: dimension9 = profile3.Dimensions.AddLength(line5)
5853: stepName = "profile3.End"
5854: validation10 = profile3.[End](12)
5855: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5856: stepName = "profile3.Visible"
5857: profile3.Visible = False
5858: stepName = "doc.SetGlobalParameter"
5859: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5860: stepName = "doc.SetGlobalParameter"
5861: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5862: stepName = "doc.SetGlobalParameter"
5863: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5864: stepName = "helpers.BodyVolume"
5865: volume11 = BodyVolume(doc)
5866: stepName = "doc.Models.AddBaseTab"
5867: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5868: stepName = "helpers.CheckFeature"
5869: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5870: stepName = "helpers.FaceAt"
5871: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
5872: stepName = "doc.RefPlanes.AddParallelByDistance"
5873: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
5874: stepName = "doc.ProfileSets.Add"
5875: ps14 = doc.ProfileSets.Add()
5876: stepName = "ps14.Profiles.Add"
5877: profile15 = ps14.Profiles.Add(plane13)
5878: stepName = "profile15.Holes2d.Add"
5879: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
5880: stepName = "profile15.End"
5881: validation17 = profile15.[End](1)
5882: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
5883: stepName = "profile15.Visible"
5884: profile15.Visible = False
5885: stepName = "doc.HoleDataCollection.Add"
5886: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
5887: stepName = "helpers.BodyVolume"
5888: volume20 = BodyVolume(doc)
5889: stepName = "model.Holes.AddThroughAll"
5890: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
5891: stepName = "helpers.CheckFeature"
5892: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
5893: stepName = "helpers.BasePlane"
5894: plane21 = BasePlane(doc, "XY")
5895: stepName = "helpers.BodyVolume"
5896: volume23 = BodyVolume(doc)
5897: stepName = "model.Patterns.AddByRectangular"
5898: array107 = TypedArray("Hole", New Object() {hole19})
5899: pattern22 = model.Patterns.AddByRectangular(1, array107, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
5900: stepName = "helpers.CheckFeature"
5901: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
5902: stepName = "helpers.BasePlane"
5903: plane24 = BasePlane(doc, "YZ")
5904: stepName = "doc.RefPlanes.AddParallelByDistance"
5905: plane25 = doc.RefPlanes.AddParallelByDistance(plane24, 0.05, PlaneSide(plane24, 0, 2))
5906: stepName = "helpers.BasePlane"
5907: plane26 = BasePlane(doc, "YZ")
5908: stepName = "doc.RefPlanes.AddParallelByDistance"
5909: plane27 = doc.RefPlanes.AddParallelByDistance(plane26, 0.05, PlaneSide(plane26, 0, 2))
5910: stepName = "helpers.BodyVolume"
5911: volume29 = BodyVolume(doc)
5912: stepName = "model.MirrorCopies.Add"
5913: array108 = TypedArray("Object", New Object() {hole19, pattern22})
5914: mirror28 = model.MirrorCopies.Add(plane27, 2, array108)
5915: stepName = "helpers.CheckFeature"
5916: CheckFeature(doc, mirror28, volume29, "change", "model.MirrorCopies.Add", False)
            Case "S13d"
5918: stepName = "helpers.BasePlane"
5919: plane1 = BasePlane(doc, "XY")
5920: stepName = "doc.ProfileSets.Add"
5921: ps2 = doc.ProfileSets.Add()
5922: stepName = "ps2.Profiles.Add"
5923: profile3 = ps2.Profiles.Add(plane1)
5924: stepName = "profile3.Lines2d.AddBy2Points"
5925: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5926: stepName = "profile3.Lines2d.AddBy2Points"
5927: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5928: stepName = "profile3.Lines2d.AddBy2Points"
5929: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5930: stepName = "profile3.Lines2d.AddBy2Points"
5931: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5932: stepName = "profile3.Relations2d.AddKeypoint"
5933: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5934: stepName = "profile3.Relations2d.AddKeypoint"
5935: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5936: stepName = "profile3.Relations2d.AddKeypoint"
5937: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5938: stepName = "profile3.Relations2d.AddKeypoint"
5939: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5940: stepName = "profile3.Relations2d.AddFix"
5941: profile3.Relations2d.AddFix(line4)
5942: stepName = "profile3.Relations2d.AddFix"
5943: profile3.Relations2d.AddFix(line6)
5944: stepName = "profile3.Dimensions.Constraint"
5945: profile3.Dimensions.Constraint = False
5946: stepName = "profile3.Dimensions.AddLength"
5947: dimension8 = profile3.Dimensions.AddLength(line4)
5948: stepName = "profile3.Dimensions.AddLength"
5949: dimension9 = profile3.Dimensions.AddLength(line5)
5950: stepName = "profile3.End"
5951: validation10 = profile3.[End](12)
5952: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5953: stepName = "profile3.Visible"
5954: profile3.Visible = False
5955: stepName = "doc.SetGlobalParameter"
5956: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5957: stepName = "doc.SetGlobalParameter"
5958: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5959: stepName = "doc.SetGlobalParameter"
5960: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5961: stepName = "helpers.BodyVolume"
5962: volume11 = BodyVolume(doc)
5963: stepName = "doc.Models.AddBaseTab"
5964: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5965: stepName = "helpers.CheckFeature"
5966: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5967: stepName = "helpers.FaceAt"
5968: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
5969: stepName = "doc.RefPlanes.AddParallelByDistance"
5970: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
5971: stepName = "doc.ProfileSets.Add"
5972: ps14 = doc.ProfileSets.Add()
5973: stepName = "ps14.Profiles.Add"
5974: profile15 = ps14.Profiles.Add(plane13)
5975: stepName = "profile15.Holes2d.Add"
5976: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
5977: stepName = "profile15.End"
5978: validation17 = profile15.[End](1)
5979: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
5980: stepName = "profile15.Visible"
5981: profile15.Visible = False
5982: stepName = "doc.HoleDataCollection.Add"
5983: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
5984: stepName = "helpers.BodyVolume"
5985: volume20 = BodyVolume(doc)
5986: stepName = "model.Holes.AddThroughAll"
5987: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
5988: stepName = "helpers.CheckFeature"
5989: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
5990: stepName = "helpers.BasePlane"
5991: plane21 = BasePlane(doc, "XY")
5992: stepName = "helpers.BodyVolume"
5993: volume23 = BodyVolume(doc)
5994: stepName = "model.Patterns.AddByRectangular"
5995: array109 = TypedArray("Hole", New Object() {hole19})
5996: pattern22 = model.Patterns.AddByRectangular(1, array109, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
5997: stepName = "helpers.CheckFeature"
5998: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
5999: stepName = "helpers.BasePlane"
6000: plane24 = BasePlane(doc, "YZ")
6001: stepName = "doc.RefPlanes.AddParallelByDistance"
6002: plane25 = doc.RefPlanes.AddParallelByDistance(plane24, 0.05, PlaneSide(plane24, 0, 2))
6003: stepName = "helpers.BasePlane"
6004: plane26 = BasePlane(doc, "YZ")
6005: stepName = "doc.RefPlanes.AddParallelByDistance"
6006: plane27 = doc.RefPlanes.AddParallelByDistance(plane26, 0.05, PlaneSide(plane26, 0, 2))
6007: stepName = "helpers.BodyVolume"
6008: volume29 = BodyVolume(doc)
6009: stepName = "model.MirrorCopies.Add"
6010: array110 = TypedArray("Object", New Object() {hole19, pattern22})
6011: mirror28 = model.MirrorCopies.Add(plane27, 2, array110)
6012: stepName = "helpers.CheckFeature"
6013: CheckFeature(doc, mirror28, volume29, "change", "model.MirrorCopies.Add", False)
6014: stepName = "helpers.MakeFlatPattern"
6015: MakeFlatPattern(doc, model)
            Case "A01a"
6017: stepName = "helpers.Dependency"
6018: filename1 = Dependency("P01a")
6019: stepName = "doc.Occurrences.AddByFilename"
6020: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6021: stepName = "helpers.ClearInitialRelations"
6022: ClearInitialRelations(occurrence2)
6023: stepName = "occurrence2.PutTransform"
6024: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6025: stepName = "doc.Relations3d.AddGround"
6026: ground3 = doc.Relations3d.AddGround(occurrence2)
6027: stepName = "helpers.Dependency"
6028: filename4 = Dependency("P02a")
6029: stepName = "doc.Occurrences.AddByFilename"
6030: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6031: stepName = "helpers.ClearInitialRelations"
6032: ClearInitialRelations(occurrence5)
6033: stepName = "occurrence5.PutTransform"
6034: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6035: stepName = "helpers.CheckAssembly"
6036: CheckAssembly(doc, 2, 1, 0)
            Case "A01b"
6038: stepName = "helpers.Dependency"
6039: filename1 = Dependency("P01a")
6040: stepName = "doc.Occurrences.AddByFilename"
6041: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6042: stepName = "helpers.ClearInitialRelations"
6043: ClearInitialRelations(occurrence2)
6044: stepName = "occurrence2.PutTransform"
6045: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6046: stepName = "doc.Relations3d.AddGround"
6047: ground3 = doc.Relations3d.AddGround(occurrence2)
6048: stepName = "helpers.Dependency"
6049: filename4 = Dependency("P02a")
6050: stepName = "doc.Occurrences.AddByFilename"
6051: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6052: stepName = "helpers.ClearInitialRelations"
6053: ClearInitialRelations(occurrence5)
6054: stepName = "occurrence5.PutTransform"
6055: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6056: stepName = "ground3.Delete"
6057: ground3.Delete()
6058: stepName = "helpers.CheckAssembly"
6059: CheckAssembly(doc, 2, 0, 0)
            Case "A01c"
6061: stepName = "helpers.Dependency"
6062: filename1 = Dependency("P01a")
6063: stepName = "doc.Occurrences.AddByFilename"
6064: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6065: stepName = "helpers.ClearInitialRelations"
6066: ClearInitialRelations(occurrence2)
6067: stepName = "occurrence2.PutTransform"
6068: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6069: stepName = "doc.Relations3d.AddGround"
6070: ground3 = doc.Relations3d.AddGround(occurrence2)
6071: stepName = "helpers.Dependency"
6072: filename4 = Dependency("P02a")
6073: stepName = "doc.Occurrences.AddByFilename"
6074: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6075: stepName = "helpers.ClearInitialRelations"
6076: ClearInitialRelations(occurrence5)
6077: stepName = "occurrence5.PutTransform"
6078: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6079: stepName = "doc.Relations3d.AddGround"
6080: ground6 = doc.Relations3d.AddGround(occurrence5)
6081: stepName = "helpers.CheckAssembly"
6082: CheckAssembly(doc, 2, 2, 0)
            Case "A01d"
6084: stepName = "helpers.Dependency"
6085: filename1 = Dependency("P01a")
6086: stepName = "doc.Occurrences.AddByFilename"
6087: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6088: stepName = "helpers.ClearInitialRelations"
6089: ClearInitialRelations(occurrence2)
6090: stepName = "occurrence2.PutTransform"
6091: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6092: stepName = "doc.Relations3d.AddGround"
6093: ground3 = doc.Relations3d.AddGround(occurrence2)
6094: stepName = "helpers.Dependency"
6095: filename4 = Dependency("P02a")
6096: stepName = "doc.Occurrences.AddByFilename"
6097: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6098: stepName = "helpers.ClearInitialRelations"
6099: ClearInitialRelations(occurrence5)
6100: stepName = "occurrence5.PutTransform"
6101: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6102: stepName = "occurrence5.Visible"
6103: occurrence5.Visible = False
6104: stepName = "helpers.CheckAssembly"
6105: CheckAssembly(doc, 2, 1, 0)
            Case "A01e"
6107: stepName = "helpers.Dependency"
6108: filename1 = Dependency("P01a")
6109: stepName = "doc.Occurrences.AddByFilename"
6110: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6111: stepName = "helpers.ClearInitialRelations"
6112: ClearInitialRelations(occurrence2)
6113: stepName = "occurrence2.PutTransform"
6114: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6115: stepName = "doc.Relations3d.AddGround"
6116: ground3 = doc.Relations3d.AddGround(occurrence2)
6117: stepName = "helpers.Dependency"
6118: filename4 = Dependency("P02a")
6119: stepName = "doc.Occurrences.AddByFilename"
6120: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6121: stepName = "helpers.ClearInitialRelations"
6122: ClearInitialRelations(occurrence5)
6123: stepName = "occurrence5.PutTransform"
6124: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6125: stepName = "helpers.SuppressOccurrence"
6126: SuppressOccurrence(occurrence5, True)
6127: stepName = "helpers.CheckAssembly"
6128: CheckAssembly(doc, 1, 1, 0)
            Case "A02a"
6130: stepName = "helpers.Dependency"
6131: filename1 = Dependency("P01a")
6132: stepName = "doc.Occurrences.AddByFilename"
6133: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6134: stepName = "helpers.ClearInitialRelations"
6135: ClearInitialRelations(occurrence2)
6136: stepName = "occurrence2.PutTransform"
6137: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6138: stepName = "doc.Relations3d.AddGround"
6139: ground3 = doc.Relations3d.AddGround(occurrence2)
6140: stepName = "helpers.Dependency"
6141: filename4 = Dependency("P02a")
6142: stepName = "doc.Occurrences.AddByFilename"
6143: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6144: stepName = "helpers.ClearInitialRelations"
6145: ClearInitialRelations(occurrence5)
6146: stepName = "occurrence5.PutTransform"
6147: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6148: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6149: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6150: stepName = "helpers.FaceAt"
6151: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
6152: stepName = "doc.CreateReference"
6153: reference8 = doc.CreateReference(occurrence5, face7)
6154: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6155: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6156: stepName = "helpers.FaceAt"
6157: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
6158: stepName = "doc.CreateReference"
6159: reference11 = doc.CreateReference(occurrence2, face10)
6160: stepName = "doc.Relations3d.AddPlanar"
6161: array111 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
6162: array112 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
6163: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array111, array112)
6164: stepName = "relation12.FixedOffset"
6165: relation12.FixedOffset = True
6166: stepName = "relation12.Offset"
6167: relation12.Offset = 0.0
6168: stepName = "relation12.NormalsAligned"
6169: relation12.NormalsAligned = False
6170: stepName = "helpers.CheckJoint"
6171: CheckJoint(relation12, "planar", 0.0, 0.0, False)
6172: stepName = "helpers.CheckAssembly"
6173: CheckAssembly(doc, 2, 2, 1)
            Case "A02b"
6175: stepName = "helpers.Dependency"
6176: filename1 = Dependency("P01a")
6177: stepName = "doc.Occurrences.AddByFilename"
6178: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6179: stepName = "helpers.ClearInitialRelations"
6180: ClearInitialRelations(occurrence2)
6181: stepName = "occurrence2.PutTransform"
6182: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6183: stepName = "doc.Relations3d.AddGround"
6184: ground3 = doc.Relations3d.AddGround(occurrence2)
6185: stepName = "helpers.Dependency"
6186: filename4 = Dependency("P02a")
6187: stepName = "doc.Occurrences.AddByFilename"
6188: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6189: stepName = "helpers.ClearInitialRelations"
6190: ClearInitialRelations(occurrence5)
6191: stepName = "occurrence5.PutTransform"
6192: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6193: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6194: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6195: stepName = "helpers.FaceAt"
6196: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
6197: stepName = "doc.CreateReference"
6198: reference8 = doc.CreateReference(occurrence5, face7)
6199: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6200: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6201: stepName = "helpers.FaceAt"
6202: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
6203: stepName = "doc.CreateReference"
6204: reference11 = doc.CreateReference(occurrence2, face10)
6205: stepName = "doc.Relations3d.AddPlanar"
6206: array113 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
6207: array114 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
6208: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array113, array114)
6209: stepName = "relation12.FixedOffset"
6210: relation12.FixedOffset = True
6211: stepName = "relation12.Offset"
6212: relation12.Offset = 0.005
6213: stepName = "relation12.NormalsAligned"
6214: relation12.NormalsAligned = False
6215: stepName = "helpers.CheckJoint"
6216: CheckJoint(relation12, "planar", 0.005, 0.0, False)
6217: stepName = "helpers.CheckAssembly"
6218: CheckAssembly(doc, 2, 2, 1)
            Case "A03a"
6220: stepName = "helpers.Dependency"
6221: filename1 = Dependency("P01a")
6222: stepName = "doc.Occurrences.AddByFilename"
6223: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6224: stepName = "helpers.ClearInitialRelations"
6225: ClearInitialRelations(occurrence2)
6226: stepName = "occurrence2.PutTransform"
6227: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6228: stepName = "doc.Relations3d.AddGround"
6229: ground3 = doc.Relations3d.AddGround(occurrence2)
6230: stepName = "helpers.Dependency"
6231: filename4 = Dependency("P02a")
6232: stepName = "doc.Occurrences.AddByFilename"
6233: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6234: stepName = "helpers.ClearInitialRelations"
6235: ClearInitialRelations(occurrence5)
6236: stepName = "occurrence5.PutTransform"
6237: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6238: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6239: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6240: stepName = "helpers.FaceAt"
6241: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
6242: stepName = "doc.CreateReference"
6243: reference8 = doc.CreateReference(occurrence5, face7)
6244: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6245: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6246: stepName = "helpers.FaceAt"
6247: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
6248: stepName = "doc.CreateReference"
6249: reference11 = doc.CreateReference(occurrence2, face10)
6250: stepName = "doc.Relations3d.AddPlanar"
6251: array115 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
6252: array116 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
6253: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array115, array116)
6254: stepName = "relation12.FixedOffset"
6255: relation12.FixedOffset = True
6256: stepName = "relation12.Offset"
6257: relation12.Offset = 0.0
6258: stepName = "relation12.NormalsAligned"
6259: relation12.NormalsAligned = True
6260: stepName = "helpers.CheckJoint"
6261: CheckJoint(relation12, "planar", 0.0, 0.0, True)
6262: stepName = "helpers.CheckAssembly"
6263: CheckAssembly(doc, 2, 2, 1)
            Case "A03b"
6265: stepName = "helpers.Dependency"
6266: filename1 = Dependency("P01a")
6267: stepName = "doc.Occurrences.AddByFilename"
6268: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6269: stepName = "helpers.ClearInitialRelations"
6270: ClearInitialRelations(occurrence2)
6271: stepName = "occurrence2.PutTransform"
6272: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6273: stepName = "doc.Relations3d.AddGround"
6274: ground3 = doc.Relations3d.AddGround(occurrence2)
6275: stepName = "helpers.Dependency"
6276: filename4 = Dependency("P02a")
6277: stepName = "doc.Occurrences.AddByFilename"
6278: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6279: stepName = "helpers.ClearInitialRelations"
6280: ClearInitialRelations(occurrence5)
6281: stepName = "occurrence5.PutTransform"
6282: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6283: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6284: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6285: stepName = "helpers.FaceAt"
6286: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
6287: stepName = "doc.CreateReference"
6288: reference8 = doc.CreateReference(occurrence5, face7)
6289: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6290: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6291: stepName = "helpers.FaceAt"
6292: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
6293: stepName = "doc.CreateReference"
6294: reference11 = doc.CreateReference(occurrence2, face10)
6295: stepName = "doc.Relations3d.AddPlanar"
6296: array117 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
6297: array118 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
6298: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array117, array118)
6299: stepName = "relation12.FixedOffset"
6300: relation12.FixedOffset = True
6301: stepName = "relation12.Offset"
6302: relation12.Offset = 0.005
6303: stepName = "relation12.NormalsAligned"
6304: relation12.NormalsAligned = True
6305: stepName = "helpers.CheckJoint"
6306: CheckJoint(relation12, "planar", 0.005, 0.0, True)
6307: stepName = "helpers.CheckAssembly"
6308: CheckAssembly(doc, 2, 2, 1)
            Case "A04a"
6310: stepName = "helpers.Dependency"
6311: filename1 = Dependency("P01a")
6312: stepName = "doc.Occurrences.AddByFilename"
6313: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6314: stepName = "helpers.ClearInitialRelations"
6315: ClearInitialRelations(occurrence2)
6316: stepName = "occurrence2.PutTransform"
6317: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6318: stepName = "doc.Relations3d.AddGround"
6319: ground3 = doc.Relations3d.AddGround(occurrence2)
6320: stepName = "helpers.Dependency"
6321: filename4 = Dependency("P02a")
6322: stepName = "doc.Occurrences.AddByFilename"
6323: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6324: stepName = "helpers.ClearInitialRelations"
6325: ClearInitialRelations(occurrence5)
6326: stepName = "occurrence5.PutTransform"
6327: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6328: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6329: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
6330: stepName = "helpers.FaceAt"
6331: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
6332: stepName = "doc.CreateReference"
6333: reference8 = doc.CreateReference(occurrence2, face7)
6334: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6335: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
6336: stepName = "helpers.FaceAt"
6337: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
6338: stepName = "doc.CreateReference"
6339: reference11 = doc.CreateReference(occurrence5, face10)
6340: stepName = "doc.Relations3d.AddAngular"
6341: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, occurrence2, occurrence5, 0.5235987755982988, True, True, True)
6342: stepName = "helpers.CheckJoint"
6343: CheckJoint(relation12, "angular", 0.0, 0.5235987755982988, False)
6344: stepName = "helpers.CheckAssembly"
6345: CheckAssembly(doc, 2, 2, 1)
            Case "A04b"
6347: stepName = "helpers.Dependency"
6348: filename1 = Dependency("P01a")
6349: stepName = "doc.Occurrences.AddByFilename"
6350: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6351: stepName = "helpers.ClearInitialRelations"
6352: ClearInitialRelations(occurrence2)
6353: stepName = "occurrence2.PutTransform"
6354: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6355: stepName = "doc.Relations3d.AddGround"
6356: ground3 = doc.Relations3d.AddGround(occurrence2)
6357: stepName = "helpers.Dependency"
6358: filename4 = Dependency("P02a")
6359: stepName = "doc.Occurrences.AddByFilename"
6360: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6361: stepName = "helpers.ClearInitialRelations"
6362: ClearInitialRelations(occurrence5)
6363: stepName = "occurrence5.PutTransform"
6364: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6365: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6366: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
6367: stepName = "helpers.FaceAt"
6368: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
6369: stepName = "doc.CreateReference"
6370: reference8 = doc.CreateReference(occurrence2, face7)
6371: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6372: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
6373: stepName = "helpers.FaceAt"
6374: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
6375: stepName = "doc.CreateReference"
6376: reference11 = doc.CreateReference(occurrence5, face10)
6377: stepName = "doc.Relations3d.AddAngular"
6378: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, occurrence2, occurrence5, 0.7853981633974483, True, True, True)
6379: stepName = "helpers.CheckJoint"
6380: CheckJoint(relation12, "angular", 0.0, 0.7853981633974483, False)
6381: stepName = "helpers.CheckAssembly"
6382: CheckAssembly(doc, 2, 2, 1)
            Case "A05a"
6384: stepName = "helpers.Dependency"
6385: filename1 = Dependency("P03a")
6386: stepName = "doc.Occurrences.AddByFilename"
6387: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6388: stepName = "helpers.ClearInitialRelations"
6389: ClearInitialRelations(occurrence2)
6390: stepName = "occurrence2.PutTransform"
6391: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6392: stepName = "doc.Relations3d.AddGround"
6393: ground3 = doc.Relations3d.AddGround(occurrence2)
6394: stepName = "helpers.Dependency"
6395: filename4 = Dependency("P16a")
6396: stepName = "doc.Occurrences.AddByFilename"
6397: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6398: stepName = "helpers.ClearInitialRelations"
6399: ClearInitialRelations(occurrence5)
6400: stepName = "occurrence5.PutTransform"
6401: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6402: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6403: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6404: stepName = "helpers.CurvedEdgeAt"
6405: edge7 = CurvedEdgeAt(componentmodel6, 0.0025, 0.0, 0.0, 0, 1, 0)
6406: stepName = "doc.CreateReference"
6407: reference8 = doc.CreateReference(occurrence5, edge7)
6408: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6409: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6410: stepName = "helpers.CurvedEdgeAt"
6411: edge10 = CurvedEdgeAt(componentmodel9, 0.0025, 0.0, 0.01, 0, 1, 0)
6412: stepName = "doc.CreateReference"
6413: reference11 = doc.CreateReference(occurrence2, edge10)
6414: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6415: componentmodel12 = occurrence5.OccurrenceDocument.Models.Item(1)
6416: stepName = "helpers.FaceAt"
6417: face13 = FaceAt(componentmodel12, 0.0025, 0.0, 0.0, 1, 0, 0)
6418: stepName = "doc.CreateReference"
6419: reference14 = doc.CreateReference(occurrence5, face13)
6420: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6421: componentmodel15 = occurrence2.OccurrenceDocument.Models.Item(1)
6422: stepName = "helpers.FaceAt"
6423: face16 = FaceAt(componentmodel15, 0.0025, 0.0, 0.01, -1, 0, 0)
6424: stepName = "doc.CreateReference"
6425: reference17 = doc.CreateReference(occurrence2, face16)
6426: stepName = "doc.Relations3d.AddAxial"
6427: axial18 = doc.Relations3d.AddAxial(reference14, reference17, False)
6428: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6429: componentmodel19 = occurrence5.OccurrenceDocument.Models.Item(1)
6430: stepName = "helpers.FaceAt"
6431: face20 = FaceAt(componentmodel19, 0.0025, 0.0, 0.0, 0, 0, -1)
6432: stepName = "doc.CreateReference"
6433: reference21 = doc.CreateReference(occurrence5, face20)
6434: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6435: componentmodel22 = occurrence2.OccurrenceDocument.Models.Item(1)
6436: stepName = "helpers.FaceAt"
6437: face23 = FaceAt(componentmodel22, 0.0025, 0.0, 0.01, 0, 0, 1)
6438: stepName = "doc.CreateReference"
6439: reference24 = doc.CreateReference(occurrence2, face23)
6440: stepName = "doc.Relations3d.AddPlanar"
6441: array119 = TypedArray("Double", New Object() {0.0025, 0.0, 0.0})
6442: array120 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
6443: relation25 = doc.Relations3d.AddPlanar(reference21, reference24, False, array119, array120)
6444: stepName = "relation25.FixedOffset"
6445: relation25.FixedOffset = True
6446: stepName = "relation25.Offset"
6447: relation25.Offset = 0.0
6448: stepName = "relation25.NormalsAligned"
6449: relation25.NormalsAligned = False
6450: stepName = "helpers.CheckJoint"
6451: CheckJoint(axial18, "axial", 0.0, 0.0, False)
6452: stepName = "helpers.CheckJoint"
6453: CheckJoint(relation25, "planar", 0.0, 0.0, False)
6454: stepName = "helpers.CheckAssembly"
6455: CheckAssembly(doc, 2, 3, 2)
            Case "A05b"
6457: stepName = "helpers.Dependency"
6458: filename1 = Dependency("P03a")
6459: stepName = "doc.Occurrences.AddByFilename"
6460: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6461: stepName = "helpers.ClearInitialRelations"
6462: ClearInitialRelations(occurrence2)
6463: stepName = "occurrence2.PutTransform"
6464: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6465: stepName = "doc.Relations3d.AddGround"
6466: ground3 = doc.Relations3d.AddGround(occurrence2)
6467: stepName = "helpers.Dependency"
6468: filename4 = Dependency("P16a")
6469: stepName = "doc.Occurrences.AddByFilename"
6470: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6471: stepName = "helpers.ClearInitialRelations"
6472: ClearInitialRelations(occurrence5)
6473: stepName = "occurrence5.PutTransform"
6474: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6475: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6476: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6477: stepName = "helpers.CurvedEdgeAt"
6478: edge7 = CurvedEdgeAt(componentmodel6, 0.0025, 0.0, 0.0, 0, 1, 0)
6479: stepName = "doc.CreateReference"
6480: reference8 = doc.CreateReference(occurrence5, edge7)
6481: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6482: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6483: stepName = "helpers.CurvedEdgeAt"
6484: edge10 = CurvedEdgeAt(componentmodel9, 0.0025, 0.0, 0.01, 0, 1, 0)
6485: stepName = "doc.CreateReference"
6486: reference11 = doc.CreateReference(occurrence2, edge10)
6487: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6488: componentmodel12 = occurrence5.OccurrenceDocument.Models.Item(1)
6489: stepName = "helpers.FaceAt"
6490: face13 = FaceAt(componentmodel12, 0.0025, 0.0, 0.0, 1, 0, 0)
6491: stepName = "doc.CreateReference"
6492: reference14 = doc.CreateReference(occurrence5, face13)
6493: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6494: componentmodel15 = occurrence2.OccurrenceDocument.Models.Item(1)
6495: stepName = "helpers.FaceAt"
6496: face16 = FaceAt(componentmodel15, 0.0025, 0.0, 0.01, -1, 0, 0)
6497: stepName = "doc.CreateReference"
6498: reference17 = doc.CreateReference(occurrence2, face16)
6499: stepName = "doc.Relations3d.AddAxial"
6500: axial18 = doc.Relations3d.AddAxial(reference14, reference17, False)
6501: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6502: componentmodel19 = occurrence5.OccurrenceDocument.Models.Item(1)
6503: stepName = "helpers.FaceAt"
6504: face20 = FaceAt(componentmodel19, 0.0025, 0.0, 0.0, 0, 0, -1)
6505: stepName = "doc.CreateReference"
6506: reference21 = doc.CreateReference(occurrence5, face20)
6507: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6508: componentmodel22 = occurrence2.OccurrenceDocument.Models.Item(1)
6509: stepName = "helpers.FaceAt"
6510: face23 = FaceAt(componentmodel22, 0.0025, 0.0, 0.01, 0, 0, 1)
6511: stepName = "doc.CreateReference"
6512: reference24 = doc.CreateReference(occurrence2, face23)
6513: stepName = "doc.Relations3d.AddPlanar"
6514: array121 = TypedArray("Double", New Object() {0.0025, 0.0, 0.0})
6515: array122 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
6516: relation25 = doc.Relations3d.AddPlanar(reference21, reference24, False, array121, array122)
6517: stepName = "relation25.FixedOffset"
6518: relation25.FixedOffset = True
6519: stepName = "relation25.Offset"
6520: relation25.Offset = 0.002
6521: stepName = "relation25.NormalsAligned"
6522: relation25.NormalsAligned = False
6523: stepName = "helpers.CheckJoint"
6524: CheckJoint(axial18, "axial", 0.0, 0.0, False)
6525: stepName = "helpers.CheckJoint"
6526: CheckJoint(relation25, "planar", 0.002, 0.0, False)
6527: stepName = "helpers.CheckAssembly"
6528: CheckAssembly(doc, 2, 3, 2)
            Case "A06a"
6530: stepName = "helpers.Dependency"
6531: filename1 = Dependency("P01a")
6532: stepName = "doc.Occurrences.AddByFilename"
6533: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6534: stepName = "helpers.ClearInitialRelations"
6535: ClearInitialRelations(occurrence2)
6536: stepName = "occurrence2.PutTransform"
6537: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6538: stepName = "doc.Relations3d.AddGround"
6539: ground3 = doc.Relations3d.AddGround(occurrence2)
6540: stepName = "helpers.Dependency"
6541: filename4 = Dependency("P16a")
6542: stepName = "doc.Occurrences.AddByFilename"
6543: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6544: stepName = "helpers.ClearInitialRelations"
6545: ClearInitialRelations(occurrence5)
6546: stepName = "occurrence5.PutTransform"
6547: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6548: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6549: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6550: stepName = "helpers.FaceAt"
6551: face7 = FaceAt(componentmodel6, 0.0025, 0.0, 0.01, 1, 0, 0)
6552: stepName = "doc.CreateReference"
6553: reference8 = doc.CreateReference(occurrence5, face7)
6554: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6555: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6556: stepName = "helpers.FaceAt"
6557: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
6558: stepName = "doc.CreateReference"
6559: reference11 = doc.CreateReference(occurrence2, face10)
6560: stepName = "doc.Relations3d.AddTangent"
6561: array123 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
6562: array124 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
6563: relation12 = doc.Relations3d.AddTangent(reference8, reference11, array123, array124, 0.0, True)
6564: stepName = "helpers.CheckJoint"
6565: CheckJoint(relation12, "tangent", 0.0, 0.0, False)
6566: stepName = "helpers.CheckAssembly"
6567: CheckAssembly(doc, 2, 2, 1)
            Case "A06b"
6569: stepName = "helpers.Dependency"
6570: filename1 = Dependency("P01a")
6571: stepName = "doc.Occurrences.AddByFilename"
6572: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6573: stepName = "helpers.ClearInitialRelations"
6574: ClearInitialRelations(occurrence2)
6575: stepName = "occurrence2.PutTransform"
6576: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6577: stepName = "doc.Relations3d.AddGround"
6578: ground3 = doc.Relations3d.AddGround(occurrence2)
6579: stepName = "helpers.Dependency"
6580: filename4 = Dependency("P16a")
6581: stepName = "doc.Occurrences.AddByFilename"
6582: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6583: stepName = "helpers.ClearInitialRelations"
6584: ClearInitialRelations(occurrence5)
6585: stepName = "occurrence5.PutTransform"
6586: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6587: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6588: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6589: stepName = "helpers.FaceAt"
6590: face7 = FaceAt(componentmodel6, 0.0025, 0.0, 0.01, 1, 0, 0)
6591: stepName = "doc.CreateReference"
6592: reference8 = doc.CreateReference(occurrence5, face7)
6593: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6594: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6595: stepName = "helpers.FaceAt"
6596: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
6597: stepName = "doc.CreateReference"
6598: reference11 = doc.CreateReference(occurrence2, face10)
6599: stepName = "doc.Relations3d.AddTangent"
6600: array125 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
6601: array126 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
6602: relation12 = doc.Relations3d.AddTangent(reference8, reference11, array125, array126, 0.0, False)
6603: stepName = "helpers.CheckJoint"
6604: CheckJoint(relation12, "tangent", 0.0, 0.0, False)
6605: stepName = "helpers.CheckAssembly"
6606: CheckAssembly(doc, 2, 2, 1)
            Case "A07a"
6608: stepName = "helpers.Dependency"
6609: filename1 = Dependency("P01a")
6610: stepName = "doc.Occurrences.AddByFilename"
6611: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6612: stepName = "helpers.ClearInitialRelations"
6613: ClearInitialRelations(occurrence2)
6614: stepName = "occurrence2.PutTransform"
6615: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6616: stepName = "doc.Relations3d.AddGround"
6617: ground3 = doc.Relations3d.AddGround(occurrence2)
6618: stepName = "helpers.Dependency"
6619: filename4 = Dependency("P02a")
6620: stepName = "doc.Occurrences.AddByFilename"
6621: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6622: stepName = "helpers.ClearInitialRelations"
6623: ClearInitialRelations(occurrence5)
6624: stepName = "occurrence5.PutTransform"
6625: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6626: stepName = "helpers.CheckAssembly"
6627: CheckAssembly(doc, 2, 1, 0)
            Case "A07b"
6629: stepName = "helpers.Dependency"
6630: filename1 = Dependency("P01a")
6631: stepName = "doc.Occurrences.AddByFilename"
6632: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6633: stepName = "helpers.ClearInitialRelations"
6634: ClearInitialRelations(occurrence2)
6635: stepName = "occurrence2.PutTransform"
6636: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6637: stepName = "doc.Relations3d.AddGround"
6638: ground3 = doc.Relations3d.AddGround(occurrence2)
6639: stepName = "helpers.Dependency"
6640: filename4 = Dependency("P02a")
6641: stepName = "doc.Occurrences.AddByFilename"
6642: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6643: stepName = "helpers.ClearInitialRelations"
6644: ClearInitialRelations(occurrence5)
6645: stepName = "occurrence5.PutTransform"
6646: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6647: stepName = "helpers.CheckAssembly"
6648: CheckAssembly(doc, 2, 1, 0)
            Case "A08a"
6650: stepName = "helpers.Dependency"
6651: filename1 = Dependency("P01a")
6652: stepName = "doc.Occurrences.AddByFilename"
6653: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6654: stepName = "helpers.ClearInitialRelations"
6655: ClearInitialRelations(occurrence2)
6656: stepName = "occurrence2.PutTransform"
6657: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6658: stepName = "doc.Relations3d.AddGround"
6659: ground3 = doc.Relations3d.AddGround(occurrence2)
6660: stepName = "helpers.Dependency"
6661: filename4 = Dependency("P02a")
6662: stepName = "doc.Occurrences.AddByFilename"
6663: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6664: stepName = "helpers.ClearInitialRelations"
6665: ClearInitialRelations(occurrence5)
6666: stepName = "occurrence5.PutTransform"
6667: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6668: stepName = "helpers.AssemblyState"
6669: array127 = TypedArray("Occurrence", New Object() {occurrence5})
6670: AssemblyState(doc, array127, "second", "master", True)
6671: stepName = "helpers.CheckAssembly"
6672: CheckAssembly(doc, 2, 1, 0)
            Case "A08b"
6674: stepName = "helpers.Dependency"
6675: filename1 = Dependency("P01a")
6676: stepName = "doc.Occurrences.AddByFilename"
6677: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6678: stepName = "helpers.ClearInitialRelations"
6679: ClearInitialRelations(occurrence2)
6680: stepName = "occurrence2.PutTransform"
6681: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6682: stepName = "doc.Relations3d.AddGround"
6683: ground3 = doc.Relations3d.AddGround(occurrence2)
6684: stepName = "helpers.Dependency"
6685: filename4 = Dependency("P02a")
6686: stepName = "doc.Occurrences.AddByFilename"
6687: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6688: stepName = "helpers.ClearInitialRelations"
6689: ClearInitialRelations(occurrence5)
6690: stepName = "occurrence5.PutTransform"
6691: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6692: stepName = "helpers.AssemblyState"
6693: array128 = TypedArray("Occurrence", New Object() {occurrence5})
6694: AssemblyState(doc, array128, "second", "second", True)
6695: stepName = "helpers.CheckAssembly"
6696: CheckAssembly(doc, 1, 1, 0)
            Case "A09a"
6698: stepName = "helpers.Dependency"
6699: filename1 = Dependency("P01a")
6700: stepName = "doc.Occurrences.AddByFilename"
6701: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6702: stepName = "helpers.ClearInitialRelations"
6703: ClearInitialRelations(occurrence2)
6704: stepName = "occurrence2.PutTransform"
6705: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6706: stepName = "doc.Relations3d.AddGround"
6707: ground3 = doc.Relations3d.AddGround(occurrence2)
6708: stepName = "helpers.Dependency"
6709: filename4 = Dependency("P02a")
6710: stepName = "doc.Occurrences.AddByFilename"
6711: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6712: stepName = "helpers.ClearInitialRelations"
6713: ClearInitialRelations(occurrence5)
6714: stepName = "occurrence5.PutTransform"
6715: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6716: stepName = "helpers.AssemblyState"
6717: array129 = TypedArray("Occurrence", New Object() {occurrence5})
6718: AssemblyState(doc, array129, "View1", "Default", False)
6719: stepName = "helpers.CheckAssembly"
6720: CheckAssembly(doc, 2, 1, 0)
            Case "A09b"
6722: stepName = "helpers.Dependency"
6723: filename1 = Dependency("P01a")
6724: stepName = "doc.Occurrences.AddByFilename"
6725: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6726: stepName = "helpers.ClearInitialRelations"
6727: ClearInitialRelations(occurrence2)
6728: stepName = "occurrence2.PutTransform"
6729: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6730: stepName = "doc.Relations3d.AddGround"
6731: ground3 = doc.Relations3d.AddGround(occurrence2)
6732: stepName = "helpers.Dependency"
6733: filename4 = Dependency("P02a")
6734: stepName = "doc.Occurrences.AddByFilename"
6735: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6736: stepName = "helpers.ClearInitialRelations"
6737: ClearInitialRelations(occurrence5)
6738: stepName = "occurrence5.PutTransform"
6739: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6740: stepName = "helpers.AssemblyState"
6741: array130 = TypedArray("Occurrence", New Object() {occurrence5})
6742: AssemblyState(doc, array130, "View1", "View1", False)
6743: stepName = "helpers.CheckAssembly"
6744: CheckAssembly(doc, 2, 1, 0)
            Case "A10a"
6746: stepName = "helpers.Dependency"
6747: filename1 = Dependency("P01a")
6748: stepName = "doc.Occurrences.AddByFilename"
6749: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6750: stepName = "helpers.ClearInitialRelations"
6751: ClearInitialRelations(occurrence2)
6752: stepName = "occurrence2.PutTransform"
6753: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6754: stepName = "doc.Relations3d.AddGround"
6755: ground3 = doc.Relations3d.AddGround(occurrence2)
6756: stepName = "helpers.Dependency"
6757: filename4 = Dependency("P02a")
6758: stepName = "doc.Occurrences.AddByFilename"
6759: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6760: stepName = "helpers.ClearInitialRelations"
6761: ClearInitialRelations(occurrence5)
6762: stepName = "occurrence5.PutTransform"
6763: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6764: stepName = "helpers.ApplyAppearance"
6765: ApplyAppearance(doc, occurrence2, "blue", "occurrence")
6766: stepName = "helpers.CheckAssembly"
6767: CheckAssembly(doc, 2, 1, 0)
            Case "A10b"
6769: stepName = "helpers.Dependency"
6770: filename1 = Dependency("P01a")
6771: stepName = "doc.Occurrences.AddByFilename"
6772: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6773: stepName = "helpers.ClearInitialRelations"
6774: ClearInitialRelations(occurrence2)
6775: stepName = "occurrence2.PutTransform"
6776: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6777: stepName = "doc.Relations3d.AddGround"
6778: ground3 = doc.Relations3d.AddGround(occurrence2)
6779: stepName = "helpers.Dependency"
6780: filename4 = Dependency("P02a")
6781: stepName = "doc.Occurrences.AddByFilename"
6782: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6783: stepName = "helpers.ClearInitialRelations"
6784: ClearInitialRelations(occurrence5)
6785: stepName = "occurrence5.PutTransform"
6786: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6787: stepName = "helpers.ApplyAppearance"
6788: ApplyAppearance(doc, occurrence2, "green", "occurrence")
6789: stepName = "helpers.CheckAssembly"
6790: CheckAssembly(doc, 2, 1, 0)
            Case "S08a"
6792: stepName = "helpers.BasePlane"
6793: plane1 = BasePlane(doc, "XZ")
6794: stepName = "doc.ProfileSets.Add"
6795: ps2 = doc.ProfileSets.Add()
6796: stepName = "ps2.Profiles.Add"
6797: profile3 = ps2.Profiles.Add(plane1)
6798: stepName = "profile3.Lines2d.AddBy2Points"
6799: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
6800: stepName = "profile3.Dimensions.Constraint"
6801: profile3.Dimensions.Constraint = False
6802: stepName = "profile3.Dimensions.AddLength"
6803: dimension5 = profile3.Dimensions.AddLength(line4)
6804: stepName = "profile3.Lines2d.AddBy2Points"
6805: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.03, 0), Coordinate(profile3, 0.05, 0.0, 0.03, 1))
6806: stepName = "profile3.Dimensions.Constraint"
6807: profile3.Dimensions.Constraint = False
6808: stepName = "profile3.Dimensions.AddLength"
6809: dimension7 = profile3.Dimensions.AddLength(line6)
6810: stepName = "profile3.Relations2d.AddKeypoint"
6811: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
6812: stepName = "profile3.Relations2d.AddFix"
6813: profile3.Relations2d.AddFix(line4)
6814: stepName = "profile3.End"
6815: validation8 = profile3.[End](12)
6816: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
6817: stepName = "profile3.Visible"
6818: profile3.Visible = False
6819: stepName = "doc.SetGlobalParameter"
6820: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6821: stepName = "doc.SetGlobalParameter"
6822: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6823: stepName = "doc.SetGlobalParameter"
6824: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6825: stepName = "helpers.BodyVolume"
6826: volume9 = BodyVolume(doc)
6827: stepName = "doc.Models.AddBaseContourFlange"
6828: model = InvokeTyped(doc.Models, "Models", "AddBaseContourFlange", New Object() {profile3, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igFinite"), ApiConstant("FeaturePropertyConstants", "igLeft"), 0.04, 0.001, 0.44, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6829: stepName = "helpers.CheckFeature"
6830: CheckFeature(doc, model, volume9, "add", "doc.Models.AddBaseContourFlange", True)
6831: stepName = "doc.Models.Item"
6832: model = doc.Models.Item(1)
6833: stepName = "helpers.CheckContourBase"
6834: CheckContourBase(doc, model, 0.05, 0.03, 0.04, 0.002, 0.001)
            Case "S08b"
6836: stepName = "helpers.BasePlane"
6837: plane1 = BasePlane(doc, "XZ")
6838: stepName = "doc.ProfileSets.Add"
6839: ps2 = doc.ProfileSets.Add()
6840: stepName = "ps2.Profiles.Add"
6841: profile3 = ps2.Profiles.Add(plane1)
6842: stepName = "profile3.Lines2d.AddBy2Points"
6843: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
6844: stepName = "profile3.Dimensions.Constraint"
6845: profile3.Dimensions.Constraint = False
6846: stepName = "profile3.Dimensions.AddLength"
6847: dimension5 = profile3.Dimensions.AddLength(line4)
6848: stepName = "profile3.Lines2d.AddBy2Points"
6849: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.03, 0), Coordinate(profile3, 0.05, 0.0, 0.03, 1))
6850: stepName = "profile3.Dimensions.Constraint"
6851: profile3.Dimensions.Constraint = False
6852: stepName = "profile3.Dimensions.AddLength"
6853: dimension7 = profile3.Dimensions.AddLength(line6)
6854: stepName = "profile3.Relations2d.AddKeypoint"
6855: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
6856: stepName = "profile3.Relations2d.AddFix"
6857: profile3.Relations2d.AddFix(line4)
6858: stepName = "profile3.End"
6859: validation8 = profile3.[End](12)
6860: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
6861: stepName = "profile3.Visible"
6862: profile3.Visible = False
6863: stepName = "doc.SetGlobalParameter"
6864: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6865: stepName = "doc.SetGlobalParameter"
6866: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6867: stepName = "doc.SetGlobalParameter"
6868: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6869: stepName = "helpers.BodyVolume"
6870: volume9 = BodyVolume(doc)
6871: stepName = "doc.Models.AddBaseContourFlange"
6872: model = InvokeTyped(doc.Models, "Models", "AddBaseContourFlange", New Object() {profile3, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igFinite"), ApiConstant("FeaturePropertyConstants", "igLeft"), 0.05, 0.001, 0.44, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6873: stepName = "helpers.CheckFeature"
6874: CheckFeature(doc, model, volume9, "add", "doc.Models.AddBaseContourFlange", True)
6875: stepName = "doc.Models.Item"
6876: model = doc.Models.Item(1)
6877: stepName = "helpers.CheckContourBase"
6878: CheckContourBase(doc, model, 0.05, 0.03, 0.05, 0.002, 0.001)
            Case "S11a"
6880: stepName = "helpers.BasePlane"
6881: plane1 = BasePlane(doc, "XY")
6882: stepName = "doc.ProfileSets.Add"
6883: ps2 = doc.ProfileSets.Add()
6884: stepName = "ps2.Profiles.Add"
6885: profile3 = ps2.Profiles.Add(plane1)
6886: stepName = "profile3.Lines2d.AddBy2Points"
6887: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6888: stepName = "profile3.Lines2d.AddBy2Points"
6889: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6890: stepName = "profile3.Lines2d.AddBy2Points"
6891: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6892: stepName = "profile3.Lines2d.AddBy2Points"
6893: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6894: stepName = "profile3.Relations2d.AddKeypoint"
6895: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6896: stepName = "profile3.Relations2d.AddKeypoint"
6897: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6898: stepName = "profile3.Relations2d.AddKeypoint"
6899: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6900: stepName = "profile3.Relations2d.AddKeypoint"
6901: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6902: stepName = "profile3.Relations2d.AddFix"
6903: profile3.Relations2d.AddFix(line4)
6904: stepName = "profile3.Relations2d.AddFix"
6905: profile3.Relations2d.AddFix(line6)
6906: stepName = "profile3.Dimensions.Constraint"
6907: profile3.Dimensions.Constraint = False
6908: stepName = "profile3.Dimensions.AddLength"
6909: dimension8 = profile3.Dimensions.AddLength(line4)
6910: stepName = "profile3.Dimensions.AddLength"
6911: dimension9 = profile3.Dimensions.AddLength(line5)
6912: stepName = "profile3.End"
6913: validation10 = profile3.[End](12)
6914: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6915: stepName = "profile3.Visible"
6916: profile3.Visible = False
6917: stepName = "doc.SetGlobalParameter"
6918: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6919: stepName = "doc.SetGlobalParameter"
6920: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6921: stepName = "doc.SetGlobalParameter"
6922: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6923: stepName = "helpers.BodyVolume"
6924: volume11 = BodyVolume(doc)
6925: stepName = "doc.Models.AddBaseTab"
6926: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6927: stepName = "helpers.CheckFeature"
6928: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6929: stepName = "helpers.EdgeAt"
6930: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6931: stepName = "helpers.FlangeDiagnostic"
6932: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6933: stepName = "helpers.BodyVolume"
6934: volume15 = BodyVolume(doc)
6935: stepName = "model.MultiEdgeFlanges.Add"
6936: array131 = TypedArray("Object", New Object() {edge12})
6937: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array131, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6938: stepName = "helpers.CheckFeature"
6939: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6940: stepName = "helpers.FaceAt"
6941: face17 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
6942: stepName = "helpers.BendFace"
6943: bend18 = BendFace(model)
6944: stepName = "helpers.BodyVolume"
6945: volume19 = BodyVolume(doc)
6946: stepName = "model.Unbends.Add"
6947: unbend16 = InvokeTyped(model.Unbends, "Unbends", "Add", New Object() {face17, bend18})
6948: stepName = "helpers.CheckFeature"
6949: CheckFeature(doc, unbend16, volume19, "change", "model.Unbends.Add", False)
            Case "S14a"
6951: stepName = "helpers.BasePlane"
6952: plane1 = BasePlane(doc, "XY")
6953: stepName = "doc.ProfileSets.Add"
6954: ps2 = doc.ProfileSets.Add()
6955: stepName = "ps2.Profiles.Add"
6956: profile3 = ps2.Profiles.Add(plane1)
6957: stepName = "profile3.Lines2d.AddBy2Points"
6958: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6959: stepName = "profile3.Lines2d.AddBy2Points"
6960: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6961: stepName = "profile3.Lines2d.AddBy2Points"
6962: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6963: stepName = "profile3.Lines2d.AddBy2Points"
6964: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6965: stepName = "profile3.Relations2d.AddKeypoint"
6966: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6967: stepName = "profile3.Relations2d.AddKeypoint"
6968: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6969: stepName = "profile3.Relations2d.AddKeypoint"
6970: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6971: stepName = "profile3.Relations2d.AddKeypoint"
6972: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6973: stepName = "profile3.Relations2d.AddFix"
6974: profile3.Relations2d.AddFix(line4)
6975: stepName = "profile3.Relations2d.AddFix"
6976: profile3.Relations2d.AddFix(line6)
6977: stepName = "profile3.Dimensions.Constraint"
6978: profile3.Dimensions.Constraint = False
6979: stepName = "profile3.Dimensions.AddLength"
6980: dimension8 = profile3.Dimensions.AddLength(line4)
6981: stepName = "profile3.Dimensions.AddLength"
6982: dimension9 = profile3.Dimensions.AddLength(line5)
6983: stepName = "profile3.End"
6984: validation10 = profile3.[End](12)
6985: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6986: stepName = "profile3.Visible"
6987: profile3.Visible = False
6988: stepName = "doc.SetGlobalParameter"
6989: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6990: stepName = "doc.SetGlobalParameter"
6991: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6992: stepName = "doc.SetGlobalParameter"
6993: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6994: stepName = "helpers.BodyVolume"
6995: volume11 = BodyVolume(doc)
6996: stepName = "doc.Models.AddBaseTab"
6997: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6998: stepName = "helpers.CheckFeature"
6999: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7000: stepName = "helpers.EdgeAt"
7001: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
7002: stepName = "helpers.FlangeDiagnostic"
7003: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
7004: stepName = "helpers.BodyVolume"
7005: volume15 = BodyVolume(doc)
7006: stepName = "model.MultiEdgeFlanges.Add"
7007: array132 = TypedArray("Object", New Object() {edge12})
7008: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array132, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7009: stepName = "helpers.CheckFeature"
7010: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
7011: stepName = "helpers.BasePlane"
7012: plane16 = BasePlane(doc, "XZ")
7013: stepName = "doc.RefPlanes.AddParallelByDistance"
7014: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 1, 2))
7015: stepName = "helpers.BasePlane"
7016: plane18 = BasePlane(doc, "XZ")
7017: stepName = "doc.RefPlanes.AddParallelByDistance"
7018: plane19 = doc.RefPlanes.AddParallelByDistance(plane18, 0.03, PlaneSide(plane18, 1, 2))
7019: stepName = "helpers.BodyVolume"
7020: volume21 = BodyVolume(doc)
7021: stepName = "model.MirrorCopies.Add"
7022: array133 = TypedArray("MultiEdgeFlange", New Object() {flange14})
7023: mirror20 = model.MirrorCopies.Add(plane19, 1, array133)
7024: stepName = "helpers.CheckFeature"
7025: CheckFeature(doc, mirror20, volume21, "change", "model.MirrorCopies.Add", False)
            Case "S15a"
7027: stepName = "helpers.BasePlane"
7028: plane1 = BasePlane(doc, "XY")
7029: stepName = "doc.ProfileSets.Add"
7030: ps2 = doc.ProfileSets.Add()
7031: stepName = "ps2.Profiles.Add"
7032: profile3 = ps2.Profiles.Add(plane1)
7033: stepName = "profile3.Lines2d.AddBy2Points"
7034: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7035: stepName = "profile3.Lines2d.AddBy2Points"
7036: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7037: stepName = "profile3.Lines2d.AddBy2Points"
7038: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7039: stepName = "profile3.Lines2d.AddBy2Points"
7040: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7041: stepName = "profile3.Relations2d.AddKeypoint"
7042: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7043: stepName = "profile3.Relations2d.AddKeypoint"
7044: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7045: stepName = "profile3.Relations2d.AddKeypoint"
7046: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7047: stepName = "profile3.Relations2d.AddKeypoint"
7048: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7049: stepName = "profile3.Relations2d.AddFix"
7050: profile3.Relations2d.AddFix(line4)
7051: stepName = "profile3.Relations2d.AddFix"
7052: profile3.Relations2d.AddFix(line6)
7053: stepName = "profile3.Dimensions.Constraint"
7054: profile3.Dimensions.Constraint = False
7055: stepName = "profile3.Dimensions.AddLength"
7056: dimension8 = profile3.Dimensions.AddLength(line4)
7057: stepName = "profile3.Dimensions.AddLength"
7058: dimension9 = profile3.Dimensions.AddLength(line5)
7059: stepName = "profile3.End"
7060: validation10 = profile3.[End](12)
7061: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7062: stepName = "profile3.Visible"
7063: profile3.Visible = False
7064: stepName = "doc.SetGlobalParameter"
7065: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7066: stepName = "doc.SetGlobalParameter"
7067: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7068: stepName = "doc.SetGlobalParameter"
7069: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7070: stepName = "helpers.BodyVolume"
7071: volume11 = BodyVolume(doc)
7072: stepName = "doc.Models.AddBaseTab"
7073: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7074: stepName = "helpers.CheckFeature"
7075: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7076: stepName = "helpers.EdgeAt"
7077: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
7078: stepName = "helpers.EdgeAt"
7079: edge13 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
7080: stepName = "helpers.BodyVolume"
7081: volume15 = BodyVolume(doc)
7082: stepName = "model.Rounds.Add"
7083: array134 = TypedArray("Edge", New Object() {edge12, edge13})
7084: array135 = TypedArray("Double", New Object() {0.003, 0.003})
7085: round14 = model.Rounds.Add(2, array134, array135)
7086: stepName = "helpers.CheckFeature"
7087: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "S15b"
7089: stepName = "helpers.BasePlane"
7090: plane1 = BasePlane(doc, "XY")
7091: stepName = "doc.ProfileSets.Add"
7092: ps2 = doc.ProfileSets.Add()
7093: stepName = "ps2.Profiles.Add"
7094: profile3 = ps2.Profiles.Add(plane1)
7095: stepName = "profile3.Lines2d.AddBy2Points"
7096: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7097: stepName = "profile3.Lines2d.AddBy2Points"
7098: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7099: stepName = "profile3.Lines2d.AddBy2Points"
7100: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7101: stepName = "profile3.Lines2d.AddBy2Points"
7102: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7103: stepName = "profile3.Relations2d.AddKeypoint"
7104: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7105: stepName = "profile3.Relations2d.AddKeypoint"
7106: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7107: stepName = "profile3.Relations2d.AddKeypoint"
7108: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7109: stepName = "profile3.Relations2d.AddKeypoint"
7110: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7111: stepName = "profile3.Relations2d.AddFix"
7112: profile3.Relations2d.AddFix(line4)
7113: stepName = "profile3.Relations2d.AddFix"
7114: profile3.Relations2d.AddFix(line6)
7115: stepName = "profile3.Dimensions.Constraint"
7116: profile3.Dimensions.Constraint = False
7117: stepName = "profile3.Dimensions.AddLength"
7118: dimension8 = profile3.Dimensions.AddLength(line4)
7119: stepName = "profile3.Dimensions.AddLength"
7120: dimension9 = profile3.Dimensions.AddLength(line5)
7121: stepName = "profile3.End"
7122: validation10 = profile3.[End](12)
7123: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7124: stepName = "profile3.Visible"
7125: profile3.Visible = False
7126: stepName = "doc.SetGlobalParameter"
7127: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7128: stepName = "doc.SetGlobalParameter"
7129: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7130: stepName = "doc.SetGlobalParameter"
7131: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7132: stepName = "helpers.BodyVolume"
7133: volume11 = BodyVolume(doc)
7134: stepName = "doc.Models.AddBaseTab"
7135: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7136: stepName = "helpers.CheckFeature"
7137: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7138: stepName = "helpers.EdgeAt"
7139: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
7140: stepName = "helpers.EdgeAt"
7141: edge13 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
7142: stepName = "helpers.BodyVolume"
7143: volume15 = BodyVolume(doc)
7144: stepName = "model.Rounds.Add"
7145: array136 = TypedArray("Edge", New Object() {edge12, edge13})
7146: array137 = TypedArray("Double", New Object() {0.003, 0.003})
7147: round14 = model.Rounds.Add(2, array136, array137)
7148: stepName = "helpers.CheckFeature"
7149: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
7150: stepName = "helpers.FaceAt"
7151: face16 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
7152: stepName = "doc.RefPlanes.AddParallelByDistance"
7153: plane17 = doc.RefPlanes.AddParallelByDistance(face16, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7154: stepName = "doc.ProfileSets.Add"
7155: ps18 = doc.ProfileSets.Add()
7156: stepName = "ps18.Profiles.Add"
7157: profile19 = ps18.Profiles.Add(plane17)
7158: stepName = "profile19.Lines2d.AddBy2Points"
7159: line20 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, -0.005, 0.05, 0.002, 0), Coordinate(profile19, -0.005, 0.05, 0.002, 1), Coordinate(profile19, 0.01, 0.05, 0.002, 0), Coordinate(profile19, 0.01, 0.05, 0.002, 1))
7160: stepName = "profile19.Lines2d.AddBy2Points"
7161: line21 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, 0.01, 0.05, 0.002, 0), Coordinate(profile19, 0.01, 0.05, 0.002, 1), Coordinate(profile19, 0.01, 0.065, 0.002, 0), Coordinate(profile19, 0.01, 0.065, 0.002, 1))
7162: stepName = "profile19.Lines2d.AddBy2Points"
7163: line22 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, 0.01, 0.065, 0.002, 0), Coordinate(profile19, 0.01, 0.065, 0.002, 1), Coordinate(profile19, -0.005, 0.065, 0.002, 0), Coordinate(profile19, -0.005, 0.065, 0.002, 1))
7164: stepName = "profile19.Lines2d.AddBy2Points"
7165: line23 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, -0.005, 0.065, 0.002, 0), Coordinate(profile19, -0.005, 0.065, 0.002, 1), Coordinate(profile19, -0.005, 0.05, 0.002, 0), Coordinate(profile19, -0.005, 0.05, 0.002, 1))
7166: stepName = "profile19.Relations2d.AddKeypoint"
7167: profile19.Relations2d.AddKeypoint(line20, 1, line21, 0)
7168: stepName = "profile19.Relations2d.AddKeypoint"
7169: profile19.Relations2d.AddKeypoint(line21, 1, line22, 0)
7170: stepName = "profile19.Relations2d.AddKeypoint"
7171: profile19.Relations2d.AddKeypoint(line22, 1, line23, 0)
7172: stepName = "profile19.Relations2d.AddKeypoint"
7173: profile19.Relations2d.AddKeypoint(line23, 1, line20, 0)
7174: stepName = "profile19.Relations2d.AddFix"
7175: profile19.Relations2d.AddFix(line20)
7176: stepName = "profile19.Relations2d.AddFix"
7177: profile19.Relations2d.AddFix(line22)
7178: stepName = "profile19.Dimensions.Constraint"
7179: profile19.Dimensions.Constraint = False
7180: stepName = "profile19.Dimensions.AddLength"
7181: dimension24 = profile19.Dimensions.AddLength(line20)
7182: stepName = "profile19.Dimensions.AddLength"
7183: dimension25 = profile19.Dimensions.AddLength(line21)
7184: stepName = "profile19.End"
7185: validation26 = profile19.[End](12)
7186: If CInt(validation26) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation26))
7187: stepName = "profile19.Visible"
7188: profile19.Visible = False
7189: stepName = "helpers.BodyVolume"
7190: volume28 = BodyVolume(doc)
7191: stepName = "model.ExtrudedCutouts.AddThroughAll"
7192: feature27 = model.ExtrudedCutouts.AddThroughAll(profile19, 1, PlaneSide(plane17, 2, 1))
7193: stepName = "helpers.CheckFeature"
7194: CheckFeature(doc, feature27, volume28, "change", "model.ExtrudedCutouts.AddThroughAll", False)
            Case "X01a"
7196: stepName = "helpers.BasePlane"
7197: plane1 = BasePlane(doc, "XY")
7198: stepName = "doc.ProfileSets.Add"
7199: ps2 = doc.ProfileSets.Add()
7200: stepName = "ps2.Profiles.Add"
7201: profile3 = ps2.Profiles.Add(plane1)
7202: stepName = "profile3.Lines2d.AddBy2Points"
7203: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
7204: stepName = "profile3.Lines2d.AddBy2Points"
7205: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
7206: stepName = "profile3.Lines2d.AddBy2Points"
7207: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1))
7208: stepName = "profile3.Lines2d.AddBy2Points"
7209: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7210: stepName = "profile3.Relations2d.AddKeypoint"
7211: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7212: stepName = "profile3.Relations2d.AddKeypoint"
7213: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7214: stepName = "profile3.Relations2d.AddKeypoint"
7215: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7216: stepName = "profile3.Relations2d.AddKeypoint"
7217: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7218: stepName = "profile3.Relations2d.AddFix"
7219: profile3.Relations2d.AddFix(line4)
7220: stepName = "profile3.Relations2d.AddFix"
7221: profile3.Relations2d.AddFix(line6)
7222: stepName = "profile3.Dimensions.Constraint"
7223: profile3.Dimensions.Constraint = False
7224: stepName = "profile3.Dimensions.AddLength"
7225: dimension8 = profile3.Dimensions.AddLength(line4)
7226: stepName = "profile3.Dimensions.AddLength"
7227: dimension9 = profile3.Dimensions.AddLength(line5)
7228: stepName = "profile3.Lines2d.AddBy2Points"
7229: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
7230: stepName = "profile3.Lines2d.AddBy2Points"
7231: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
7232: stepName = "profile3.Lines2d.AddBy2Points"
7233: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
7234: stepName = "profile3.Lines2d.AddBy2Points"
7235: line13 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
7236: stepName = "profile3.Relations2d.AddKeypoint"
7237: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
7238: stepName = "profile3.Relations2d.AddKeypoint"
7239: profile3.Relations2d.AddKeypoint(line11, 1, line12, 0)
7240: stepName = "profile3.Relations2d.AddKeypoint"
7241: profile3.Relations2d.AddKeypoint(line12, 1, line13, 0)
7242: stepName = "profile3.Relations2d.AddKeypoint"
7243: profile3.Relations2d.AddKeypoint(line13, 1, line10, 0)
7244: stepName = "profile3.Relations2d.AddFix"
7245: profile3.Relations2d.AddFix(line10)
7246: stepName = "profile3.Relations2d.AddFix"
7247: profile3.Relations2d.AddFix(line12)
7248: stepName = "profile3.Dimensions.Constraint"
7249: profile3.Dimensions.Constraint = False
7250: stepName = "profile3.Dimensions.AddLength"
7251: dimension14 = profile3.Dimensions.AddLength(line10)
7252: stepName = "profile3.Dimensions.AddLength"
7253: dimension15 = profile3.Dimensions.AddLength(line11)
7254: stepName = "profile3.End"
7255: validation16 = profile3.[End](1)
7256: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
7257: stepName = "profile3.Visible"
7258: profile3.Visible = False
7259: stepName = "helpers.BodyVolume"
7260: volume17 = BodyVolume(doc)
7261: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7262: array138 = TypedArray("Profile", New Object() {profile3})
7263: model = doc.Models.AddFiniteExtrudedProtrusion(1, array138, PlaneSide(plane1, 2, 2), 0.005)
7264: stepName = "helpers.CheckFeature"
7265: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7266: stepName = "model.ExtrudedProtrusions.Item"
7267: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "X01b"
7269: stepName = "helpers.BasePlane"
7270: plane1 = BasePlane(doc, "XY")
7271: stepName = "doc.ProfileSets.Add"
7272: ps2 = doc.ProfileSets.Add()
7273: stepName = "ps2.Profiles.Add"
7274: profile3 = ps2.Profiles.Add(plane1)
7275: stepName = "profile3.Lines2d.AddBy2Points"
7276: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
7277: stepName = "profile3.Lines2d.AddBy2Points"
7278: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
7279: stepName = "profile3.Lines2d.AddBy2Points"
7280: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1))
7281: stepName = "profile3.Lines2d.AddBy2Points"
7282: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7283: stepName = "profile3.Relations2d.AddKeypoint"
7284: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7285: stepName = "profile3.Relations2d.AddKeypoint"
7286: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7287: stepName = "profile3.Relations2d.AddKeypoint"
7288: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7289: stepName = "profile3.Relations2d.AddKeypoint"
7290: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7291: stepName = "profile3.Relations2d.AddFix"
7292: profile3.Relations2d.AddFix(line4)
7293: stepName = "profile3.Relations2d.AddFix"
7294: profile3.Relations2d.AddFix(line6)
7295: stepName = "profile3.Dimensions.Constraint"
7296: profile3.Dimensions.Constraint = False
7297: stepName = "profile3.Dimensions.AddLength"
7298: dimension8 = profile3.Dimensions.AddLength(line4)
7299: stepName = "profile3.Dimensions.AddLength"
7300: dimension9 = profile3.Dimensions.AddLength(line5)
7301: stepName = "profile3.Lines2d.AddBy2Points"
7302: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
7303: stepName = "profile3.Lines2d.AddBy2Points"
7304: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
7305: stepName = "profile3.Lines2d.AddBy2Points"
7306: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
7307: stepName = "profile3.Lines2d.AddBy2Points"
7308: line13 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
7309: stepName = "profile3.Relations2d.AddKeypoint"
7310: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
7311: stepName = "profile3.Relations2d.AddKeypoint"
7312: profile3.Relations2d.AddKeypoint(line11, 1, line12, 0)
7313: stepName = "profile3.Relations2d.AddKeypoint"
7314: profile3.Relations2d.AddKeypoint(line12, 1, line13, 0)
7315: stepName = "profile3.Relations2d.AddKeypoint"
7316: profile3.Relations2d.AddKeypoint(line13, 1, line10, 0)
7317: stepName = "profile3.Relations2d.AddFix"
7318: profile3.Relations2d.AddFix(line10)
7319: stepName = "profile3.Relations2d.AddFix"
7320: profile3.Relations2d.AddFix(line12)
7321: stepName = "profile3.Dimensions.Constraint"
7322: profile3.Dimensions.Constraint = False
7323: stepName = "profile3.Dimensions.AddLength"
7324: dimension14 = profile3.Dimensions.AddLength(line10)
7325: stepName = "profile3.Dimensions.AddLength"
7326: dimension15 = profile3.Dimensions.AddLength(line11)
7327: stepName = "profile3.End"
7328: validation16 = profile3.[End](1)
7329: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
7330: stepName = "profile3.Visible"
7331: profile3.Visible = False
7332: stepName = "helpers.BodyVolume"
7333: volume17 = BodyVolume(doc)
7334: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7335: array139 = TypedArray("Profile", New Object() {profile3})
7336: model = doc.Models.AddFiniteExtrudedProtrusion(1, array139, PlaneSide(plane1, 2, 2), 0.005)
7337: stepName = "helpers.CheckFeature"
7338: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7339: stepName = "model.ExtrudedProtrusions.Item"
7340: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "X01c"
7342: stepName = "helpers.BasePlane"
7343: plane1 = BasePlane(doc, "XY")
7344: stepName = "doc.ProfileSets.Add"
7345: ps2 = doc.ProfileSets.Add()
7346: stepName = "ps2.Profiles.Add"
7347: profile3 = ps2.Profiles.Add(plane1)
7348: stepName = "profile3.Lines2d.AddBy2Points"
7349: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
7350: stepName = "profile3.Lines2d.AddBy2Points"
7351: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
7352: stepName = "profile3.Lines2d.AddBy2Points"
7353: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
7354: stepName = "profile3.Lines2d.AddBy2Points"
7355: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
7356: stepName = "profile3.Relations2d.AddKeypoint"
7357: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7358: stepName = "profile3.Relations2d.AddKeypoint"
7359: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7360: stepName = "profile3.Relations2d.AddKeypoint"
7361: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7362: stepName = "profile3.Relations2d.AddKeypoint"
7363: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7364: stepName = "profile3.Relations2d.AddFix"
7365: profile3.Relations2d.AddFix(line4)
7366: stepName = "profile3.Relations2d.AddFix"
7367: profile3.Relations2d.AddFix(line6)
7368: stepName = "profile3.End"
7369: validation8 = profile3.[End](1)
7370: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
7371: stepName = "profile3.Visible"
7372: profile3.Visible = False
7373: stepName = "helpers.BodyVolume"
7374: volume9 = BodyVolume(doc)
7375: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7376: array140 = TypedArray("Profile", New Object() {profile3})
7377: model = doc.Models.AddFiniteExtrudedProtrusion(1, array140, PlaneSide(plane1, 2, 2), 0.005)
7378: stepName = "helpers.CheckFeature"
7379: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7380: stepName = "model.ExtrudedProtrusions.Item"
7381: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X02a"
7383: stepName = "helpers.BasePlane"
7384: plane1 = BasePlane(doc, "XY")
7385: stepName = "doc.ProfileSets.Add"
7386: ps2 = doc.ProfileSets.Add()
7387: stepName = "ps2.Profiles.Add"
7388: profile3 = ps2.Profiles.Add(plane1)
7389: stepName = "profile3.Lines2d.AddBy2Points"
7390: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1))
7391: stepName = "profile3.Lines2d.AddBy2Points"
7392: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1))
7393: stepName = "profile3.Lines2d.AddBy2Points"
7394: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1))
7395: stepName = "profile3.Lines2d.AddBy2Points"
7396: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1))
7397: stepName = "profile3.Relations2d.AddKeypoint"
7398: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7399: stepName = "profile3.Relations2d.AddKeypoint"
7400: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7401: stepName = "profile3.Relations2d.AddKeypoint"
7402: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7403: stepName = "profile3.Relations2d.AddKeypoint"
7404: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7405: stepName = "profile3.Relations2d.AddFix"
7406: profile3.Relations2d.AddFix(line4)
7407: stepName = "profile3.Relations2d.AddFix"
7408: profile3.Relations2d.AddFix(line6)
7409: stepName = "profile3.Dimensions.Constraint"
7410: profile3.Dimensions.Constraint = False
7411: stepName = "profile3.Dimensions.AddLength"
7412: dimension8 = profile3.Dimensions.AddLength(line4)
7413: stepName = "profile3.Dimensions.AddLength"
7414: dimension9 = profile3.Dimensions.AddLength(line5)
7415: stepName = "profile3.Circles2d.AddByCenterRadius"
7416: circle10 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.005)
7417: stepName = "profile3.Relations2d.AddFix"
7418: profile3.Relations2d.AddFix(circle10)
7419: stepName = "profile3.Dimensions.Constraint"
7420: profile3.Dimensions.Constraint = False
7421: stepName = "profile3.Dimensions.AddCircularDiameter"
7422: dimension11 = profile3.Dimensions.AddCircularDiameter(circle10)
7423: stepName = "profile3.End"
7424: validation12 = profile3.[End](8193)
7425: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
7426: stepName = "profile3.Visible"
7427: profile3.Visible = False
7428: stepName = "helpers.BodyVolume"
7429: volume13 = BodyVolume(doc)
7430: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7431: array141 = TypedArray("Profile", New Object() {profile3})
7432: model = doc.Models.AddFiniteExtrudedProtrusion(1, array141, PlaneSide(plane1, 2, 2), 0.005)
7433: stepName = "helpers.CheckFeature"
7434: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7435: stepName = "model.ExtrudedProtrusions.Item"
7436: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X02b"
7438: stepName = "helpers.BasePlane"
7439: plane1 = BasePlane(doc, "XY")
7440: stepName = "doc.ProfileSets.Add"
7441: ps2 = doc.ProfileSets.Add()
7442: stepName = "ps2.Profiles.Add"
7443: profile3 = ps2.Profiles.Add(plane1)
7444: stepName = "profile3.Circles2d.AddByCenterRadius"
7445: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.005)
7446: stepName = "profile3.Relations2d.AddFix"
7447: profile3.Relations2d.AddFix(circle4)
7448: stepName = "profile3.End"
7449: validation5 = profile3.[End](1)
7450: If CInt(validation5) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation5))
7451: stepName = "profile3.Visible"
7452: profile3.Visible = False
7453: stepName = "helpers.BodyVolume"
7454: volume6 = BodyVolume(doc)
7455: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7456: array142 = TypedArray("Profile", New Object() {profile3})
7457: model = doc.Models.AddFiniteExtrudedProtrusion(1, array142, PlaneSide(plane1, 2, 2), 0.005)
7458: stepName = "helpers.CheckFeature"
7459: CheckFeature(doc, model, volume6, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7460: stepName = "model.ExtrudedProtrusions.Item"
7461: feature7 = model.ExtrudedProtrusions.Item(1)
            Case "X02c"
7463: stepName = "helpers.BasePlane"
7464: plane1 = BasePlane(doc, "XY")
7465: stepName = "doc.ProfileSets.Add"
7466: ps2 = doc.ProfileSets.Add()
7467: stepName = "ps2.Profiles.Add"
7468: profile3 = ps2.Profiles.Add(plane1)
7469: stepName = "profile3.Lines2d.AddBy2Points"
7470: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1))
7471: stepName = "profile3.Lines2d.AddBy2Points"
7472: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1))
7473: stepName = "profile3.Lines2d.AddBy2Points"
7474: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1))
7475: stepName = "profile3.Lines2d.AddBy2Points"
7476: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1))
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
7489: stepName = "profile3.End"
7490: validation8 = profile3.[End](1)
7491: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
7492: stepName = "profile3.Visible"
7493: profile3.Visible = False
7494: stepName = "helpers.BodyVolume"
7495: volume9 = BodyVolume(doc)
7496: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7497: array143 = TypedArray("Profile", New Object() {profile3})
7498: model = doc.Models.AddFiniteExtrudedProtrusion(1, array143, PlaneSide(plane1, 2, 2), 0.005)
7499: stepName = "helpers.CheckFeature"
7500: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7501: stepName = "model.ExtrudedProtrusions.Item"
7502: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X03a"
7504: stepName = "helpers.BasePlane"
7505: plane1 = BasePlane(doc, "XY")
7506: stepName = "doc.ProfileSets.Add"
7507: ps2 = doc.ProfileSets.Add()
7508: stepName = "ps2.Profiles.Add"
7509: profile3 = ps2.Profiles.Add(plane1)
7510: stepName = "profile3.Lines2d.AddBy2Points"
7511: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
7512: stepName = "profile3.Lines2d.AddBy2Points"
7513: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
7514: stepName = "profile3.Lines2d.AddBy2Points"
7515: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
7516: stepName = "profile3.Lines2d.AddBy2Points"
7517: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
7518: stepName = "profile3.Relations2d.AddKeypoint"
7519: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7520: stepName = "profile3.Relations2d.AddKeypoint"
7521: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7522: stepName = "profile3.Relations2d.AddKeypoint"
7523: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7524: stepName = "profile3.Relations2d.AddKeypoint"
7525: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7526: stepName = "profile3.Relations2d.AddFix"
7527: profile3.Relations2d.AddFix(line4)
7528: stepName = "profile3.Relations2d.AddFix"
7529: profile3.Relations2d.AddFix(line6)
7530: stepName = "profile3.End"
7531: validation8 = profile3.[End](1)
7532: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
7533: stepName = "profile3.Visible"
7534: profile3.Visible = False
7535: stepName = "helpers.BodyVolume"
7536: volume9 = BodyVolume(doc)
7537: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7538: array144 = TypedArray("Profile", New Object() {profile3})
7539: model = doc.Models.AddFiniteExtrudedProtrusion(1, array144, PlaneSide(plane1, 2, 2), 0.005)
7540: stepName = "helpers.CheckFeature"
7541: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7542: stepName = "model.ExtrudedProtrusions.Item"
7543: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X03b"
7545: stepName = "helpers.BasePlane"
7546: plane1 = BasePlane(doc, "XY")
7547: stepName = "doc.ProfileSets.Add"
7548: ps2 = doc.ProfileSets.Add()
7549: stepName = "ps2.Profiles.Add"
7550: profile3 = ps2.Profiles.Add(plane1)
7551: stepName = "profile3.Lines2d.AddBy2Points"
7552: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7553: stepName = "profile3.Lines2d.AddBy2Points"
7554: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
7555: stepName = "profile3.Lines2d.AddBy2Points"
7556: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
7557: stepName = "profile3.Lines2d.AddBy2Points"
7558: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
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
7571: stepName = "profile3.End"
7572: validation8 = profile3.[End](1)
7573: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
7574: stepName = "profile3.Visible"
7575: profile3.Visible = False
7576: stepName = "helpers.BodyVolume"
7577: volume9 = BodyVolume(doc)
7578: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7579: array145 = TypedArray("Profile", New Object() {profile3})
7580: model = doc.Models.AddFiniteExtrudedProtrusion(1, array145, PlaneSide(plane1, 2, 2), 0.005)
7581: stepName = "helpers.CheckFeature"
7582: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7583: stepName = "model.ExtrudedProtrusions.Item"
7584: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X03c"
7586: stepName = "helpers.BasePlane"
7587: plane1 = BasePlane(doc, "XY")
7588: stepName = "doc.ProfileSets.Add"
7589: ps2 = doc.ProfileSets.Add()
7590: stepName = "ps2.Profiles.Add"
7591: profile3 = ps2.Profiles.Add(plane1)
7592: stepName = "profile3.Lines2d.AddBy2Points"
7593: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
7594: stepName = "profile3.Lines2d.AddBy2Points"
7595: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7596: stepName = "profile3.Lines2d.AddBy2Points"
7597: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
7598: stepName = "profile3.Lines2d.AddBy2Points"
7599: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
7600: stepName = "profile3.Lines2d.AddBy2Points"
7601: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
7602: stepName = "profile3.Lines2d.AddBy2Points"
7603: line9 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.05, 0.03, 0.0, 0), Coordinate(profile3, 0.05, 0.03, 0.0, 1))
7604: stepName = "profile3.Lines2d.AddBy2Points"
7605: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.03, 0.0, 0), Coordinate(profile3, 0.05, 0.03, 0.0, 1), Coordinate(profile3, 0.02, 0.03, 0.0, 0), Coordinate(profile3, 0.02, 0.03, 0.0, 1))
7606: stepName = "profile3.Lines2d.AddBy2Points"
7607: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.03, 0.0, 0), Coordinate(profile3, 0.02, 0.03, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
7608: stepName = "profile3.Relations2d.AddKeypoint"
7609: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7610: stepName = "profile3.Relations2d.AddKeypoint"
7611: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7612: stepName = "profile3.Relations2d.AddKeypoint"
7613: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7614: stepName = "profile3.Relations2d.AddKeypoint"
7615: profile3.Relations2d.AddKeypoint(line7, 1, line8, 0)
7616: stepName = "profile3.Relations2d.AddKeypoint"
7617: profile3.Relations2d.AddKeypoint(line8, 1, line9, 0)
7618: stepName = "profile3.Relations2d.AddKeypoint"
7619: profile3.Relations2d.AddKeypoint(line9, 1, line10, 0)
7620: stepName = "profile3.Relations2d.AddKeypoint"
7621: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
7622: stepName = "profile3.Relations2d.AddKeypoint"
7623: profile3.Relations2d.AddKeypoint(line11, 1, line4, 0)
7624: stepName = "profile3.Relations2d.AddFix"
7625: profile3.Relations2d.AddFix(line4)
7626: stepName = "profile3.Relations2d.AddFix"
7627: profile3.Relations2d.AddFix(line6)
7628: stepName = "profile3.Relations2d.AddFix"
7629: profile3.Relations2d.AddFix(line8)
7630: stepName = "profile3.Relations2d.AddFix"
7631: profile3.Relations2d.AddFix(line10)
7632: stepName = "profile3.End"
7633: validation12 = profile3.[End](1)
7634: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
7635: stepName = "profile3.Visible"
7636: profile3.Visible = False
7637: stepName = "helpers.BodyVolume"
7638: volume13 = BodyVolume(doc)
7639: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7640: array146 = TypedArray("Profile", New Object() {profile3})
7641: model = doc.Models.AddFiniteExtrudedProtrusion(1, array146, PlaneSide(plane1, 2, 2), 0.005)
7642: stepName = "helpers.CheckFeature"
7643: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7644: stepName = "model.ExtrudedProtrusions.Item"
7645: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X04a"
7647: stepName = "helpers.BasePlane"
7648: plane1 = BasePlane(doc, "XY")
7649: stepName = "doc.ProfileSets.Add"
7650: ps2 = doc.ProfileSets.Add()
7651: stepName = "ps2.Profiles.Add"
7652: profile3 = ps2.Profiles.Add(plane1)
7653: stepName = "profile3.Lines2d.AddBy2Points"
7654: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
7655: stepName = "profile3.Lines2d.AddBy2Points"
7656: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
7657: stepName = "profile3.Lines2d.AddBy2Points"
7658: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
7659: stepName = "profile3.Lines2d.AddBy2Points"
7660: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
7661: stepName = "profile3.Relations2d.AddKeypoint"
7662: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7663: stepName = "profile3.Relations2d.AddKeypoint"
7664: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7665: stepName = "profile3.Relations2d.AddKeypoint"
7666: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7667: stepName = "profile3.Relations2d.AddKeypoint"
7668: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7669: stepName = "profile3.Relations2d.AddFix"
7670: profile3.Relations2d.AddFix(line4)
7671: stepName = "profile3.Relations2d.AddFix"
7672: profile3.Relations2d.AddFix(line6)
7673: stepName = "profile3.Dimensions.Constraint"
7674: profile3.Dimensions.Constraint = False
7675: stepName = "profile3.Dimensions.AddLength"
7676: dimension8 = profile3.Dimensions.AddLength(line4)
7677: stepName = "profile3.Dimensions.AddLength"
7678: dimension9 = profile3.Dimensions.AddLength(line5)
7679: stepName = "profile3.End"
7680: validation10 = profile3.[End](12)
7681: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7682: stepName = "profile3.Visible"
7683: profile3.Visible = False
7684: stepName = "helpers.BodyVolume"
7685: volume11 = BodyVolume(doc)
7686: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7687: array147 = TypedArray("Profile", New Object() {profile3})
7688: model = doc.Models.AddFiniteExtrudedProtrusion(1, array147, PlaneSide(plane1, 2, 2), 0.01)
7689: stepName = "helpers.CheckFeature"
7690: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7691: stepName = "model.ExtrudedProtrusions.Item"
7692: feature12 = model.ExtrudedProtrusions.Item(1)
7693: stepName = "helpers.FaceAt"
7694: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
7695: stepName = "doc.RefPlanes.AddParallelByDistance"
7696: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7697: stepName = "doc.ProfileSets.Add"
7698: ps15 = doc.ProfileSets.Add()
7699: stepName = "ps15.Profiles.Add"
7700: profile16 = ps15.Profiles.Add(plane14)
7701: stepName = "profile16.Lines2d.AddBy2Points"
7702: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.015, 0.01, 0), Coordinate(profile16, -0.005, 0.015, 0.01, 1), Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1))
7703: stepName = "profile16.Dimensions.Constraint"
7704: profile16.Dimensions.Constraint = False
7705: stepName = "profile16.Dimensions.AddLength"
7706: dimension18 = profile16.Dimensions.AddLength(line17)
7707: stepName = "profile16.Lines2d.AddBy2Points"
7708: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1))
7709: stepName = "profile16.Dimensions.Constraint"
7710: profile16.Dimensions.Constraint = False
7711: stepName = "profile16.Dimensions.AddLength"
7712: dimension20 = profile16.Dimensions.AddLength(line19)
7713: stepName = "profile16.Lines2d.AddBy2Points"
7714: line21 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.015, 0.01, 0), Coordinate(profile16, 0.005, 0.015, 0.01, 1))
7715: stepName = "profile16.Dimensions.Constraint"
7716: profile16.Dimensions.Constraint = False
7717: stepName = "profile16.Dimensions.AddLength"
7718: dimension22 = profile16.Dimensions.AddLength(line21)
7719: stepName = "profile16.Relations2d.AddKeypoint"
7720: profile16.Relations2d.AddKeypoint(line17, 1, line19, 0)
7721: stepName = "profile16.Relations2d.AddKeypoint"
7722: profile16.Relations2d.AddKeypoint(line19, 1, line21, 0)
7723: stepName = "profile16.Relations2d.AddFix"
7724: profile16.Relations2d.AddFix(line17)
7725: stepName = "helpers.EdgeAt"
7726: edge23 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
7727: stepName = "profile16.ProjectEdge"
7728: profile16.ProjectEdge(edge23)
7729: stepName = "profile16.End"
7730: validation24 = profile16.[End](1)
7731: stepName = "profile16.Visible"
7732: profile16.Visible = False
7733: stepName = "helpers.BodyVolume"
7734: volume26 = BodyVolume(doc)
7735: stepName = "model.ExtrudedProtrusions.AddFinite"
7736: feature25 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 2, 2), 0.005)
7737: stepName = "helpers.CheckFeature"
7738: CheckFeature(doc, feature25, volume26, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "X04b"
7740: stepName = "helpers.BasePlane"
7741: plane1 = BasePlane(doc, "XY")
7742: stepName = "doc.ProfileSets.Add"
7743: ps2 = doc.ProfileSets.Add()
7744: stepName = "ps2.Profiles.Add"
7745: profile3 = ps2.Profiles.Add(plane1)
7746: stepName = "profile3.Lines2d.AddBy2Points"
7747: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
7748: stepName = "profile3.Lines2d.AddBy2Points"
7749: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
7750: stepName = "profile3.Lines2d.AddBy2Points"
7751: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
7752: stepName = "profile3.Lines2d.AddBy2Points"
7753: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
7754: stepName = "profile3.Relations2d.AddKeypoint"
7755: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7756: stepName = "profile3.Relations2d.AddKeypoint"
7757: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7758: stepName = "profile3.Relations2d.AddKeypoint"
7759: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7760: stepName = "profile3.Relations2d.AddKeypoint"
7761: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7762: stepName = "profile3.Relations2d.AddFix"
7763: profile3.Relations2d.AddFix(line4)
7764: stepName = "profile3.Relations2d.AddFix"
7765: profile3.Relations2d.AddFix(line6)
7766: stepName = "profile3.Dimensions.Constraint"
7767: profile3.Dimensions.Constraint = False
7768: stepName = "profile3.Dimensions.AddLength"
7769: dimension8 = profile3.Dimensions.AddLength(line4)
7770: stepName = "profile3.Dimensions.AddLength"
7771: dimension9 = profile3.Dimensions.AddLength(line5)
7772: stepName = "profile3.End"
7773: validation10 = profile3.[End](12)
7774: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7775: stepName = "profile3.Visible"
7776: profile3.Visible = False
7777: stepName = "helpers.BodyVolume"
7778: volume11 = BodyVolume(doc)
7779: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7780: array148 = TypedArray("Profile", New Object() {profile3})
7781: model = doc.Models.AddFiniteExtrudedProtrusion(1, array148, PlaneSide(plane1, 2, 2), 0.01)
7782: stepName = "helpers.CheckFeature"
7783: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7784: stepName = "model.ExtrudedProtrusions.Item"
7785: feature12 = model.ExtrudedProtrusions.Item(1)
7786: stepName = "helpers.FaceAt"
7787: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
7788: stepName = "doc.RefPlanes.AddParallelByDistance"
7789: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7790: stepName = "doc.ProfileSets.Add"
7791: ps15 = doc.ProfileSets.Add()
7792: stepName = "ps15.Profiles.Add"
7793: profile16 = ps15.Profiles.Add(plane14)
7794: stepName = "profile16.Lines2d.AddBy2Points"
7795: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.015, 0.01, 0), Coordinate(profile16, -0.005, 0.015, 0.01, 1), Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1))
7796: stepName = "profile16.Dimensions.Constraint"
7797: profile16.Dimensions.Constraint = False
7798: stepName = "profile16.Dimensions.AddLength"
7799: dimension18 = profile16.Dimensions.AddLength(line17)
7800: stepName = "profile16.Lines2d.AddBy2Points"
7801: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1))
7802: stepName = "profile16.Dimensions.Constraint"
7803: profile16.Dimensions.Constraint = False
7804: stepName = "profile16.Dimensions.AddLength"
7805: dimension20 = profile16.Dimensions.AddLength(line19)
7806: stepName = "profile16.Lines2d.AddBy2Points"
7807: line21 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.015, 0.01, 0), Coordinate(profile16, 0.005, 0.015, 0.01, 1))
7808: stepName = "profile16.Dimensions.Constraint"
7809: profile16.Dimensions.Constraint = False
7810: stepName = "profile16.Dimensions.AddLength"
7811: dimension22 = profile16.Dimensions.AddLength(line21)
7812: stepName = "profile16.Relations2d.AddKeypoint"
7813: profile16.Relations2d.AddKeypoint(line17, 1, line19, 0)
7814: stepName = "profile16.Relations2d.AddKeypoint"
7815: profile16.Relations2d.AddKeypoint(line19, 1, line21, 0)
7816: stepName = "profile16.Relations2d.AddFix"
7817: profile16.Relations2d.AddFix(line17)
7818: stepName = "helpers.EdgeAt"
7819: edge23 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
7820: stepName = "profile16.ProjectEdge"
7821: profile16.ProjectEdge(edge23)
7822: stepName = "profile16.End"
7823: validation24 = profile16.[End](1)
7824: stepName = "profile16.Visible"
7825: profile16.Visible = False
7826: stepName = "helpers.BodyVolume"
7827: volume26 = BodyVolume(doc)
7828: stepName = "model.ExtrudedCutouts.AddFinite"
7829: feature25 = model.ExtrudedCutouts.AddFinite(profile16, 1, PlaneSide(plane14, 2, 1), 0.003)
7830: stepName = "helpers.CheckFeature"
7831: CheckFeature(doc, feature25, volume26, "change", "model.ExtrudedCutouts.AddFinite", False)
            Case "X05a"
7833: stepName = "helpers.BasePlane"
7834: plane1 = BasePlane(doc, "XY")
7835: stepName = "doc.ProfileSets.Add"
7836: ps2 = doc.ProfileSets.Add()
7837: stepName = "ps2.Profiles.Add"
7838: profile3 = ps2.Profiles.Add(plane1)
7839: stepName = "profile3.Lines2d.AddBy2Points"
7840: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
7841: stepName = "profile3.Lines2d.AddBy2Points"
7842: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
7843: stepName = "profile3.Lines2d.AddBy2Points"
7844: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
7845: stepName = "profile3.Lines2d.AddBy2Points"
7846: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7847: stepName = "profile3.Relations2d.AddKeypoint"
7848: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7849: stepName = "profile3.Relations2d.AddKeypoint"
7850: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7851: stepName = "profile3.Relations2d.AddKeypoint"
7852: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7853: stepName = "profile3.Relations2d.AddKeypoint"
7854: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7855: stepName = "profile3.Relations2d.AddFix"
7856: profile3.Relations2d.AddFix(line4)
7857: stepName = "profile3.Relations2d.AddFix"
7858: profile3.Relations2d.AddFix(line6)
7859: stepName = "profile3.End"
7860: validation8 = profile3.[End](1)
7861: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
7862: stepName = "profile3.Visible"
7863: profile3.Visible = False
7864: stepName = "helpers.BodyVolume"
7865: volume9 = BodyVolume(doc)
7866: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7867: array149 = TypedArray("Profile", New Object() {profile3})
7868: model = doc.Models.AddFiniteExtrudedProtrusion(1, array149, PlaneSide(plane1, 2, 2), 0.005)
7869: stepName = "helpers.CheckFeature"
7870: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7871: stepName = "model.ExtrudedProtrusions.Item"
7872: feature10 = model.ExtrudedProtrusions.Item(1)
7873: stepName = "helpers.BasePlane"
7874: plane11 = BasePlane(doc, "XY")
7875: stepName = "doc.ProfileSets.Add"
7876: ps12 = doc.ProfileSets.Add()
7877: stepName = "ps12.Profiles.Add"
7878: profile13 = ps12.Profiles.Add(plane11)
7879: stepName = "profile13.Lines2d.AddBy2Points"
7880: line14 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1))
7881: stepName = "profile13.Lines2d.AddBy2Points"
7882: line15 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1))
7883: stepName = "profile13.Lines2d.AddBy2Points"
7884: line16 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1))
7885: stepName = "profile13.Lines2d.AddBy2Points"
7886: line17 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1))
7887: stepName = "profile13.Relations2d.AddKeypoint"
7888: profile13.Relations2d.AddKeypoint(line14, 1, line15, 0)
7889: stepName = "profile13.Relations2d.AddKeypoint"
7890: profile13.Relations2d.AddKeypoint(line15, 1, line16, 0)
7891: stepName = "profile13.Relations2d.AddKeypoint"
7892: profile13.Relations2d.AddKeypoint(line16, 1, line17, 0)
7893: stepName = "profile13.Relations2d.AddKeypoint"
7894: profile13.Relations2d.AddKeypoint(line17, 1, line14, 0)
7895: stepName = "profile13.Relations2d.AddFix"
7896: profile13.Relations2d.AddFix(line14)
7897: stepName = "profile13.Relations2d.AddFix"
7898: profile13.Relations2d.AddFix(line16)
7899: stepName = "profile13.End"
7900: validation18 = profile13.[End](1)
7901: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
7902: stepName = "profile13.Visible"
7903: profile13.Visible = False
7904: stepName = "helpers.BodyVolume"
7905: volume20 = BodyVolume(doc)
7906: stepName = "model.ExtrudedProtrusions.AddFinite"
7907: feature19 = model.ExtrudedProtrusions.AddFinite(profile13, 1, PlaneSide(plane11, 2, 2), 0.01)
7908: stepName = "helpers.CheckFeature"
7909: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "X05b"
7911: stepName = "helpers.BasePlane"
7912: plane1 = BasePlane(doc, "XY")
7913: stepName = "doc.ProfileSets.Add"
7914: ps2 = doc.ProfileSets.Add()
7915: stepName = "ps2.Profiles.Add"
7916: profile3 = ps2.Profiles.Add(plane1)
7917: stepName = "profile3.Lines2d.AddBy2Points"
7918: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
7919: stepName = "profile3.Lines2d.AddBy2Points"
7920: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
7921: stepName = "profile3.Lines2d.AddBy2Points"
7922: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
7923: stepName = "profile3.Lines2d.AddBy2Points"
7924: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7925: stepName = "profile3.Relations2d.AddKeypoint"
7926: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7927: stepName = "profile3.Relations2d.AddKeypoint"
7928: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7929: stepName = "profile3.Relations2d.AddKeypoint"
7930: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7931: stepName = "profile3.Relations2d.AddKeypoint"
7932: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7933: stepName = "profile3.Relations2d.AddFix"
7934: profile3.Relations2d.AddFix(line4)
7935: stepName = "profile3.Relations2d.AddFix"
7936: profile3.Relations2d.AddFix(line6)
7937: stepName = "profile3.End"
7938: validation8 = profile3.[End](1)
7939: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
7940: stepName = "profile3.Visible"
7941: profile3.Visible = False
7942: stepName = "helpers.BodyVolume"
7943: volume9 = BodyVolume(doc)
7944: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7945: array150 = TypedArray("Profile", New Object() {profile3})
7946: model = doc.Models.AddFiniteExtrudedProtrusion(1, array150, PlaneSide(plane1, 2, 2), 0.005)
7947: stepName = "helpers.CheckFeature"
7948: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7949: stepName = "model.ExtrudedProtrusions.Item"
7950: feature10 = model.ExtrudedProtrusions.Item(1)
7951: stepName = "helpers.BasePlane"
7952: plane11 = BasePlane(doc, "XY")
7953: stepName = "doc.ProfileSets.Add"
7954: ps12 = doc.ProfileSets.Add()
7955: stepName = "ps12.Profiles.Add"
7956: profile13 = ps12.Profiles.Add(plane11)
7957: stepName = "profile13.Lines2d.AddBy2Points"
7958: line14 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1))
7959: stepName = "profile13.Lines2d.AddBy2Points"
7960: line15 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1))
7961: stepName = "profile13.Lines2d.AddBy2Points"
7962: line16 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1))
7963: stepName = "profile13.Lines2d.AddBy2Points"
7964: line17 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1))
7965: stepName = "profile13.Relations2d.AddKeypoint"
7966: profile13.Relations2d.AddKeypoint(line14, 1, line15, 0)
7967: stepName = "profile13.Relations2d.AddKeypoint"
7968: profile13.Relations2d.AddKeypoint(line15, 1, line16, 0)
7969: stepName = "profile13.Relations2d.AddKeypoint"
7970: profile13.Relations2d.AddKeypoint(line16, 1, line17, 0)
7971: stepName = "profile13.Relations2d.AddKeypoint"
7972: profile13.Relations2d.AddKeypoint(line17, 1, line14, 0)
7973: stepName = "profile13.Relations2d.AddFix"
7974: profile13.Relations2d.AddFix(line14)
7975: stepName = "profile13.Relations2d.AddFix"
7976: profile13.Relations2d.AddFix(line16)
7977: stepName = "profile13.End"
7978: validation18 = profile13.[End](1)
7979: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
7980: stepName = "profile13.Visible"
7981: profile13.Visible = False
7982: stepName = "helpers.BodyVolume"
7983: volume20 = BodyVolume(doc)
7984: stepName = "model.ExtrudedProtrusions.AddFinite"
7985: feature19 = model.ExtrudedProtrusions.AddFinite(profile13, 1, PlaneSide(plane11, 2, 2), 0.015)
7986: stepName = "helpers.CheckFeature"
7987: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "X06a"
7989: stepName = "helpers.BasePlane"
7990: plane1 = BasePlane(doc, "XY")
7991: stepName = "doc.ProfileSets.Add"
7992: ps2 = doc.ProfileSets.Add()
7993: stepName = "ps2.Profiles.Add"
7994: profile3 = ps2.Profiles.Add(plane1)
7995: stepName = "profile3.Lines2d.AddBy2Points"
7996: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
7997: stepName = "profile3.Dimensions.Constraint"
7998: profile3.Dimensions.Constraint = False
7999: stepName = "profile3.Dimensions.AddLength"
8000: dimension5 = profile3.Dimensions.AddLength(line4)
8001: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
8002: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
8003: stepName = "profile3.Dimensions.Constraint"
8004: profile3.Dimensions.Constraint = False
8005: stepName = "profile3.Dimensions.AddCircularDiameter"
8006: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
8007: stepName = "profile3.Relations2d.AddKeypoint"
8008: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
8009: stepName = "profile3.Relations2d.AddFix"
8010: profile3.Relations2d.AddFix(line4)
8011: stepName = "profile3.End"
8012: validation8 = profile3.[End](12)
8013: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
8014: stepName = "profile3.Visible"
8015: profile3.Visible = False
8016: stepName = "helpers.BodyVolume"
8017: volume9 = BodyVolume(doc)
8018: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8019: array151 = TypedArray("Profile", New Object() {profile3})
8020: model = doc.Models.AddFiniteExtrudedProtrusion(1, array151, PlaneSide(plane1, 2, 2), 0.005)
8021: stepName = "helpers.CheckFeature"
8022: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8023: stepName = "model.ExtrudedProtrusions.Item"
8024: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X06b"
8026: stepName = "helpers.BasePlane"
8027: plane1 = BasePlane(doc, "XY")
8028: stepName = "doc.ProfileSets.Add"
8029: ps2 = doc.ProfileSets.Add()
8030: stepName = "ps2.Profiles.Add"
8031: profile3 = ps2.Profiles.Add(plane1)
8032: stepName = "profile3.Lines2d.AddBy2Points"
8033: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
8034: stepName = "profile3.Dimensions.Constraint"
8035: profile3.Dimensions.Constraint = False
8036: stepName = "profile3.Dimensions.AddLength"
8037: dimension5 = profile3.Dimensions.AddLength(line4)
8038: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
8039: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, -0.0, -0.0, 0.0, 0), Coordinate(profile3, -0.0, -0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
8040: stepName = "profile3.Dimensions.Constraint"
8041: profile3.Dimensions.Constraint = False
8042: stepName = "profile3.Dimensions.AddCircularDiameter"
8043: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
8044: stepName = "profile3.Relations2d.AddKeypoint"
8045: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
8046: stepName = "profile3.Relations2d.AddFix"
8047: profile3.Relations2d.AddFix(line4)
8048: stepName = "profile3.End"
8049: validation8 = profile3.[End](12)
8050: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
8051: stepName = "profile3.Visible"
8052: profile3.Visible = False
8053: stepName = "helpers.BodyVolume"
8054: volume9 = BodyVolume(doc)
8055: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8056: array152 = TypedArray("Profile", New Object() {profile3})
8057: model = doc.Models.AddFiniteExtrudedProtrusion(1, array152, PlaneSide(plane1, 2, 2), 0.005)
8058: stepName = "helpers.CheckFeature"
8059: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8060: stepName = "model.ExtrudedProtrusions.Item"
8061: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X06c"
8063: stepName = "helpers.BasePlane"
8064: plane1 = BasePlane(doc, "XY")
8065: stepName = "doc.ProfileSets.Add"
8066: ps2 = doc.ProfileSets.Add()
8067: stepName = "ps2.Profiles.Add"
8068: profile3 = ps2.Profiles.Add(plane1)
8069: stepName = "profile3.Lines2d.AddBy2Points"
8070: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.005, 0.0, 0), Coordinate(profile3, -0.01, -0.005, 0.0, 1), Coordinate(profile3, 0.01, -0.005, 0.0, 0), Coordinate(profile3, 0.01, -0.005, 0.0, 1))
8071: stepName = "profile3.Dimensions.Constraint"
8072: profile3.Dimensions.Constraint = False
8073: stepName = "profile3.Dimensions.AddLength"
8074: dimension5 = profile3.Dimensions.AddLength(line4)
8075: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
8076: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, -0.005, 0.0, 0), Coordinate(profile3, 0.01, -0.005, 0.0, 1), Coordinate(profile3, 0.01, 0.005, 0.0, 0), Coordinate(profile3, 0.01, 0.005, 0.0, 1))
8077: stepName = "profile3.Dimensions.Constraint"
8078: profile3.Dimensions.Constraint = False
8079: stepName = "profile3.Dimensions.AddCircularDiameter"
8080: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
8081: stepName = "profile3.Lines2d.AddBy2Points"
8082: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.005, 0.0, 0), Coordinate(profile3, 0.01, 0.005, 0.0, 1), Coordinate(profile3, -0.01, 0.005, 0.0, 0), Coordinate(profile3, -0.01, 0.005, 0.0, 1))
8083: stepName = "profile3.Dimensions.Constraint"
8084: profile3.Dimensions.Constraint = False
8085: stepName = "profile3.Dimensions.AddLength"
8086: dimension9 = profile3.Dimensions.AddLength(line8)
8087: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
8088: arc10 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.005, 0.0, 0), Coordinate(profile3, -0.01, 0.005, 0.0, 1), Coordinate(profile3, -0.01, -0.005, 0.0, 0), Coordinate(profile3, -0.01, -0.005, 0.0, 1))
8089: stepName = "profile3.Dimensions.Constraint"
8090: profile3.Dimensions.Constraint = False
8091: stepName = "profile3.Dimensions.AddCircularDiameter"
8092: dimension11 = profile3.Dimensions.AddCircularDiameter(arc10)
8093: stepName = "profile3.Relations2d.AddKeypoint"
8094: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
8095: stepName = "profile3.Relations2d.AddKeypoint"
8096: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
8097: stepName = "profile3.Relations2d.AddKeypoint"
8098: profile3.Relations2d.AddKeypoint(line8, 1, arc10, 1)
8099: stepName = "profile3.Relations2d.AddFix"
8100: profile3.Relations2d.AddFix(line4)
8101: stepName = "profile3.End"
8102: validation12 = profile3.[End](12)
8103: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
8104: stepName = "profile3.Visible"
8105: profile3.Visible = False
8106: stepName = "helpers.BodyVolume"
8107: volume13 = BodyVolume(doc)
8108: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8109: array153 = TypedArray("Profile", New Object() {profile3})
8110: model = doc.Models.AddFiniteExtrudedProtrusion(1, array153, PlaneSide(plane1, 2, 2), 0.005)
8111: stepName = "helpers.CheckFeature"
8112: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8113: stepName = "model.ExtrudedProtrusions.Item"
8114: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X07a"
8116: stepName = "helpers.BasePlane"
8117: plane1 = BasePlane(doc, "XY")
8118: stepName = "doc.ProfileSets.Add"
8119: ps2 = doc.ProfileSets.Add()
8120: stepName = "ps2.Profiles.Add"
8121: profile3 = ps2.Profiles.Add(plane1)
8122: stepName = "profile3.Lines2d.AddBy2Points"
8123: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
8124: stepName = "profile3.Lines2d.AddBy2Points"
8125: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
8126: stepName = "profile3.Lines2d.AddBy2Points"
8127: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
8128: stepName = "profile3.Lines2d.AddBy2Points"
8129: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
8130: stepName = "profile3.Relations2d.AddKeypoint"
8131: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8132: stepName = "profile3.Relations2d.AddKeypoint"
8133: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8134: stepName = "profile3.Relations2d.AddKeypoint"
8135: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8136: stepName = "profile3.Relations2d.AddKeypoint"
8137: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8138: stepName = "profile3.Relations2d.AddFix"
8139: profile3.Relations2d.AddFix(line4)
8140: stepName = "profile3.Relations2d.AddFix"
8141: profile3.Relations2d.AddFix(line6)
8142: stepName = "profile3.Dimensions.Constraint"
8143: profile3.Dimensions.Constraint = False
8144: stepName = "profile3.Dimensions.AddLength"
8145: dimension8 = profile3.Dimensions.AddLength(line4)
8146: stepName = "profile3.Dimensions.AddLength"
8147: dimension9 = profile3.Dimensions.AddLength(line5)
8148: stepName = "profile3.Lines2d.AddBy2Points"
8149: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
8150: stepName = "profile3.ToggleConstruction"
8151: profile3.ToggleConstruction(line10)
8152: stepName = "profile3.Relations2d.AddFix"
8153: profile3.Relations2d.AddFix(line10)
8154: stepName = "profile3.Lines2d.AddBy2Points"
8155: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
8156: stepName = "profile3.ToggleConstruction"
8157: profile3.ToggleConstruction(line11)
8158: stepName = "profile3.Relations2d.AddFix"
8159: profile3.Relations2d.AddFix(line11)
8160: stepName = "profile3.End"
8161: validation12 = profile3.[End](1)
8162: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
8163: stepName = "profile3.Visible"
8164: profile3.Visible = False
8165: stepName = "helpers.BodyVolume"
8166: volume13 = BodyVolume(doc)
8167: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8168: array154 = TypedArray("Profile", New Object() {profile3})
8169: model = doc.Models.AddFiniteExtrudedProtrusion(1, array154, PlaneSide(plane1, 2, 2), 0.01)
8170: stepName = "helpers.CheckFeature"
8171: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8172: stepName = "model.ExtrudedProtrusions.Item"
8173: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X07b"
8175: stepName = "helpers.BasePlane"
8176: plane1 = BasePlane(doc, "XY")
8177: stepName = "doc.ProfileSets.Add"
8178: ps2 = doc.ProfileSets.Add()
8179: stepName = "ps2.Profiles.Add"
8180: profile3 = ps2.Profiles.Add(plane1)
8181: stepName = "profile3.Lines2d.AddBy2Points"
8182: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
8183: stepName = "profile3.Lines2d.AddBy2Points"
8184: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
8185: stepName = "profile3.Lines2d.AddBy2Points"
8186: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
8187: stepName = "profile3.Lines2d.AddBy2Points"
8188: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
8189: stepName = "profile3.Relations2d.AddKeypoint"
8190: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8191: stepName = "profile3.Relations2d.AddKeypoint"
8192: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8193: stepName = "profile3.Relations2d.AddKeypoint"
8194: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8195: stepName = "profile3.Relations2d.AddKeypoint"
8196: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8197: stepName = "profile3.Relations2d.AddFix"
8198: profile3.Relations2d.AddFix(line4)
8199: stepName = "profile3.Relations2d.AddFix"
8200: profile3.Relations2d.AddFix(line6)
8201: stepName = "profile3.End"
8202: validation8 = profile3.[End](1)
8203: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
8204: stepName = "profile3.Visible"
8205: profile3.Visible = False
8206: stepName = "helpers.BodyVolume"
8207: volume9 = BodyVolume(doc)
8208: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8209: array155 = TypedArray("Profile", New Object() {profile3})
8210: model = doc.Models.AddFiniteExtrudedProtrusion(1, array155, PlaneSide(plane1, 2, 2), 0.01)
8211: stepName = "helpers.CheckFeature"
8212: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8213: stepName = "model.ExtrudedProtrusions.Item"
8214: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X08a"
8216: stepName = "helpers.BasePlane"
8217: plane1 = BasePlane(doc, "XY")
8218: stepName = "doc.ProfileSets.Add"
8219: ps2 = doc.ProfileSets.Add()
8220: stepName = "ps2.Profiles.Add"
8221: profile3 = ps2.Profiles.Add(plane1)
8222: stepName = "profile3.Lines2d.AddBy2Points"
8223: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
8224: stepName = "profile3.Dimensions.Constraint"
8225: profile3.Dimensions.Constraint = False
8226: stepName = "profile3.Dimensions.AddLength"
8227: dimension5 = profile3.Dimensions.AddLength(line4)
8228: stepName = "profile3.Lines2d.AddBy2Points"
8229: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.012, 0.0, 0), Coordinate(profile3, 0.01, 0.012, 0.0, 1))
8230: stepName = "profile3.Dimensions.Constraint"
8231: profile3.Dimensions.Constraint = False
8232: stepName = "profile3.Dimensions.AddLength"
8233: dimension7 = profile3.Dimensions.AddLength(line6)
8234: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
8235: arc8 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.007, 0.012, 0.0, 0), Coordinate(profile3, 0.007, 0.012, 0.0, 1), Coordinate(profile3, 0.01, 0.012, 0.0, 0), Coordinate(profile3, 0.01, 0.012, 0.0, 1), Coordinate(profile3, 0.007, 0.015, 0.0, 0), Coordinate(profile3, 0.007, 0.015, 0.0, 1))
8236: stepName = "profile3.Dimensions.Constraint"
8237: profile3.Dimensions.Constraint = False
8238: stepName = "profile3.Dimensions.AddCircularDiameter"
8239: dimension9 = profile3.Dimensions.AddCircularDiameter(arc8)
8240: stepName = "profile3.Lines2d.AddBy2Points"
8241: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.007, 0.015, 0.0, 0), Coordinate(profile3, 0.007, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
8242: stepName = "profile3.Dimensions.Constraint"
8243: profile3.Dimensions.Constraint = False
8244: stepName = "profile3.Dimensions.AddLength"
8245: dimension11 = profile3.Dimensions.AddLength(line10)
8246: stepName = "profile3.Lines2d.AddBy2Points"
8247: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
8248: stepName = "profile3.Dimensions.Constraint"
8249: profile3.Dimensions.Constraint = False
8250: stepName = "profile3.Dimensions.AddLength"
8251: dimension13 = profile3.Dimensions.AddLength(line12)
8252: stepName = "profile3.Relations2d.AddKeypoint"
8253: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
8254: stepName = "profile3.Relations2d.AddKeypoint"
8255: profile3.Relations2d.AddKeypoint(line6, 1, arc8, 1)
8256: stepName = "profile3.Relations2d.AddKeypoint"
8257: profile3.Relations2d.AddKeypoint(arc8, 2, line10, 0)
8258: stepName = "profile3.Relations2d.AddKeypoint"
8259: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
8260: stepName = "profile3.Relations2d.AddFix"
8261: profile3.Relations2d.AddFix(line4)
8262: stepName = "profile3.End"
8263: validation14 = profile3.[End](12)
8264: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
8265: stepName = "profile3.Visible"
8266: profile3.Visible = False
8267: stepName = "helpers.BodyVolume"
8268: volume15 = BodyVolume(doc)
8269: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8270: array156 = TypedArray("Profile", New Object() {profile3})
8271: model = doc.Models.AddFiniteExtrudedProtrusion(1, array156, PlaneSide(plane1, 2, 2), 0.01)
8272: stepName = "helpers.CheckFeature"
8273: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8274: stepName = "model.ExtrudedProtrusions.Item"
8275: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "X08b"
8277: stepName = "helpers.BasePlane"
8278: plane1 = BasePlane(doc, "XY")
8279: stepName = "doc.ProfileSets.Add"
8280: ps2 = doc.ProfileSets.Add()
8281: stepName = "ps2.Profiles.Add"
8282: profile3 = ps2.Profiles.Add(plane1)
8283: stepName = "profile3.Lines2d.AddBy2Points"
8284: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
8285: stepName = "profile3.Dimensions.Constraint"
8286: profile3.Dimensions.Constraint = False
8287: stepName = "profile3.Dimensions.AddLength"
8288: dimension5 = profile3.Dimensions.AddLength(line4)
8289: stepName = "profile3.Lines2d.AddBy2Points"
8290: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
8291: stepName = "profile3.Dimensions.Constraint"
8292: profile3.Dimensions.Constraint = False
8293: stepName = "profile3.Dimensions.AddLength"
8294: dimension7 = profile3.Dimensions.AddLength(line6)
8295: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
8296: arc8 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.005, 0.01, 0.0, 0), Coordinate(profile3, 0.005, 0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, 0.005, 0.015, 0.0, 0), Coordinate(profile3, 0.005, 0.015, 0.0, 1))
8297: stepName = "profile3.Dimensions.Constraint"
8298: profile3.Dimensions.Constraint = False
8299: stepName = "profile3.Dimensions.AddCircularDiameter"
8300: dimension9 = profile3.Dimensions.AddCircularDiameter(arc8)
8301: stepName = "profile3.Lines2d.AddBy2Points"
8302: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.015, 0.0, 0), Coordinate(profile3, 0.005, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
8303: stepName = "profile3.Dimensions.Constraint"
8304: profile3.Dimensions.Constraint = False
8305: stepName = "profile3.Dimensions.AddLength"
8306: dimension11 = profile3.Dimensions.AddLength(line10)
8307: stepName = "profile3.Lines2d.AddBy2Points"
8308: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
8309: stepName = "profile3.Dimensions.Constraint"
8310: profile3.Dimensions.Constraint = False
8311: stepName = "profile3.Dimensions.AddLength"
8312: dimension13 = profile3.Dimensions.AddLength(line12)
8313: stepName = "profile3.Relations2d.AddKeypoint"
8314: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
8315: stepName = "profile3.Relations2d.AddKeypoint"
8316: profile3.Relations2d.AddKeypoint(line6, 1, arc8, 1)
8317: stepName = "profile3.Relations2d.AddKeypoint"
8318: profile3.Relations2d.AddKeypoint(arc8, 2, line10, 0)
8319: stepName = "profile3.Relations2d.AddKeypoint"
8320: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
8321: stepName = "profile3.Relations2d.AddFix"
8322: profile3.Relations2d.AddFix(line4)
8323: stepName = "profile3.End"
8324: validation14 = profile3.[End](12)
8325: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
8326: stepName = "profile3.Visible"
8327: profile3.Visible = False
8328: stepName = "helpers.BodyVolume"
8329: volume15 = BodyVolume(doc)
8330: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8331: array157 = TypedArray("Profile", New Object() {profile3})
8332: model = doc.Models.AddFiniteExtrudedProtrusion(1, array157, PlaneSide(plane1, 2, 2), 0.01)
8333: stepName = "helpers.CheckFeature"
8334: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8335: stepName = "model.ExtrudedProtrusions.Item"
8336: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "X09a"
8338: stepName = "helpers.BasePlane"
8339: plane1 = BasePlane(doc, "XY")
8340: stepName = "doc.ProfileSets.Add"
8341: ps2 = doc.ProfileSets.Add()
8342: stepName = "ps2.Profiles.Add"
8343: profile3 = ps2.Profiles.Add(plane1)
8344: stepName = "profile3.BSplineCurves2d.AddByPointsWithCloseOption"
8345: array158 = TypedArray("Double", New Object() {Coordinate(profile3, -0.02, 0.0, 0.0, 0), Coordinate(profile3, -0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.0, -0.01, 0.0, 0), Coordinate(profile3, 0.0, -0.01, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1)})
8346: spline4 = profile3.BSplineCurves2d.AddByPointsWithCloseOption(4, 4, array158, True)
8347: stepName = "profile3.End"
8348: validation5 = profile3.[End](12)
8349: If CInt(validation5) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation5))
8350: stepName = "profile3.Visible"
8351: profile3.Visible = False
8352: stepName = "helpers.BodyVolume"
8353: volume6 = BodyVolume(doc)
8354: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8355: array159 = TypedArray("Profile", New Object() {profile3})
8356: model = doc.Models.AddFiniteExtrudedProtrusion(1, array159, PlaneSide(plane1, 2, 2), 0.005)
8357: stepName = "helpers.CheckFeature"
8358: CheckFeature(doc, model, volume6, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8359: stepName = "model.ExtrudedProtrusions.Item"
8360: feature7 = model.ExtrudedProtrusions.Item(1)
            Case "X10a"
8362: stepName = "helpers.BasePlane"
8363: plane1 = BasePlane(doc, "XY")
8364: stepName = "doc.ProfileSets.Add"
8365: ps2 = doc.ProfileSets.Add()
8366: stepName = "ps2.Profiles.Add"
8367: profile3 = ps2.Profiles.Add(plane1)
8368: stepName = "profile3.Circles2d.AddByCenterRadius"
8369: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
8370: stepName = "profile3.Relations2d.AddFix"
8371: profile3.Relations2d.AddFix(circle4)
8372: stepName = "profile3.Dimensions.Constraint"
8373: profile3.Dimensions.Constraint = False
8374: stepName = "profile3.Dimensions.AddCircularDiameter"
8375: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
8376: stepName = "profile3.Lines2d.AddBy2Points"
8377: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
8378: stepName = "profile3.SetAxisOfRevolution"
8379: axis7 = profile3.SetAxisOfRevolution(axisline6)
8380: stepName = "profile3.End"
8381: validation8 = profile3.[End](12)
8382: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
8383: stepName = "profile3.Visible"
8384: profile3.Visible = False
8385: stepName = "helpers.BodyVolume"
8386: volume9 = BodyVolume(doc)
8387: stepName = "doc.Models.AddFiniteBaseHelix"
8388: array160 = TypedArray("Profile", New Object() {profile3})
8389: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array160, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
8390: stepName = "helpers.CheckFeature"
8391: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10b"
8393: stepName = "helpers.BasePlane"
8394: plane1 = BasePlane(doc, "XY")
8395: stepName = "doc.ProfileSets.Add"
8396: ps2 = doc.ProfileSets.Add()
8397: stepName = "ps2.Profiles.Add"
8398: profile3 = ps2.Profiles.Add(plane1)
8399: stepName = "profile3.Circles2d.AddByCenterRadius"
8400: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
8401: stepName = "profile3.Relations2d.AddFix"
8402: profile3.Relations2d.AddFix(circle4)
8403: stepName = "profile3.Dimensions.Constraint"
8404: profile3.Dimensions.Constraint = False
8405: stepName = "profile3.Dimensions.AddCircularDiameter"
8406: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
8407: stepName = "profile3.Lines2d.AddBy2Points"
8408: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
8409: stepName = "profile3.SetAxisOfRevolution"
8410: axis7 = profile3.SetAxisOfRevolution(axisline6)
8411: stepName = "profile3.End"
8412: validation8 = profile3.[End](12)
8413: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
8414: stepName = "profile3.Visible"
8415: profile3.Visible = False
8416: stepName = "helpers.BodyVolume"
8417: volume9 = BodyVolume(doc)
8418: stepName = "doc.Models.AddFiniteBaseHelix"
8419: array161 = TypedArray("Profile", New Object() {profile3})
8420: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igEnd"), 1, array161, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
8421: stepName = "helpers.CheckFeature"
8422: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10c"
8424: stepName = "helpers.BasePlane"
8425: plane1 = BasePlane(doc, "XY")
8426: stepName = "doc.ProfileSets.Add"
8427: ps2 = doc.ProfileSets.Add()
8428: stepName = "ps2.Profiles.Add"
8429: profile3 = ps2.Profiles.Add(plane1)
8430: stepName = "profile3.Circles2d.AddByCenterRadius"
8431: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
8432: stepName = "profile3.Relations2d.AddFix"
8433: profile3.Relations2d.AddFix(circle4)
8434: stepName = "profile3.Dimensions.Constraint"
8435: profile3.Dimensions.Constraint = False
8436: stepName = "profile3.Dimensions.AddCircularDiameter"
8437: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
8438: stepName = "profile3.Lines2d.AddBy2Points"
8439: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
8440: stepName = "profile3.SetAxisOfRevolution"
8441: axis7 = profile3.SetAxisOfRevolution(axisline6)
8442: stepName = "profile3.End"
8443: validation8 = profile3.[End](12)
8444: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
8445: stepName = "profile3.Visible"
8446: profile3.Visible = False
8447: stepName = "helpers.BodyVolume"
8448: volume9 = BodyVolume(doc)
8449: stepName = "doc.Models.AddFiniteBaseHelix"
8450: array162 = TypedArray("Profile", New Object() {profile3})
8451: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array162, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igLeft"))
8452: stepName = "helpers.CheckFeature"
8453: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10d"
8455: stepName = "helpers.BasePlane"
8456: plane1 = BasePlane(doc, "XY")
8457: stepName = "doc.ProfileSets.Add"
8458: ps2 = doc.ProfileSets.Add()
8459: stepName = "ps2.Profiles.Add"
8460: profile3 = ps2.Profiles.Add(plane1)
8461: stepName = "profile3.Circles2d.AddByCenterRadius"
8462: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
8463: stepName = "profile3.Relations2d.AddFix"
8464: profile3.Relations2d.AddFix(circle4)
8465: stepName = "profile3.Dimensions.Constraint"
8466: profile3.Dimensions.Constraint = False
8467: stepName = "profile3.Dimensions.AddCircularDiameter"
8468: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
8469: stepName = "profile3.Lines2d.AddBy2Points"
8470: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
8471: stepName = "profile3.SetAxisOfRevolution"
8472: axis7 = profile3.SetAxisOfRevolution(axisline6)
8473: stepName = "profile3.End"
8474: validation8 = profile3.[End](12)
8475: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
8476: stepName = "profile3.Visible"
8477: profile3.Visible = False
8478: stepName = "helpers.BodyVolume"
8479: volume9 = BodyVolume(doc)
8480: stepName = "doc.Models.AddFiniteBaseHelix"
8481: array163 = TypedArray("Profile", New Object() {profile3})
8482: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array163, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
8483: stepName = "helpers.CheckFeature"
8484: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10e"
8486: stepName = "helpers.BasePlane"
8487: plane1 = BasePlane(doc, "XY")
8488: stepName = "doc.ProfileSets.Add"
8489: ps2 = doc.ProfileSets.Add()
8490: stepName = "ps2.Profiles.Add"
8491: profile3 = ps2.Profiles.Add(plane1)
8492: stepName = "profile3.Circles2d.AddByCenterRadius"
8493: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
8494: stepName = "profile3.Relations2d.AddFix"
8495: profile3.Relations2d.AddFix(circle4)
8496: stepName = "profile3.Dimensions.Constraint"
8497: profile3.Dimensions.Constraint = False
8498: stepName = "profile3.Dimensions.AddCircularDiameter"
8499: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
8500: stepName = "profile3.Lines2d.AddBy2Points"
8501: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
8502: stepName = "profile3.SetAxisOfRevolution"
8503: axis7 = profile3.SetAxisOfRevolution(axisline6)
8504: stepName = "profile3.End"
8505: validation8 = profile3.[End](12)
8506: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
8507: stepName = "profile3.Visible"
8508: profile3.Visible = False
8509: stepName = "helpers.BodyVolume"
8510: volume9 = BodyVolume(doc)
8511: stepName = "doc.Models.AddFiniteBaseHelix"
8512: array164 = TypedArray("Profile", New Object() {profile3})
8513: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array164, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4.0, ApiConstant("FeaturePropertyConstants", "igRight"))
8514: stepName = "helpers.CheckFeature"
8515: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10g"
8517: stepName = "helpers.BasePlane"
8518: plane1 = BasePlane(doc, "XY")
8519: stepName = "doc.ProfileSets.Add"
8520: ps2 = doc.ProfileSets.Add()
8521: stepName = "ps2.Profiles.Add"
8522: profile3 = ps2.Profiles.Add(plane1)
8523: stepName = "profile3.Circles2d.AddByCenterRadius"
8524: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.008, -0.006, 0.0, 0), Coordinate(profile3, 0.008, -0.006, 0.0, 1), 0.001)
8525: stepName = "profile3.Relations2d.AddFix"
8526: profile3.Relations2d.AddFix(circle4)
8527: stepName = "profile3.Dimensions.Constraint"
8528: profile3.Dimensions.Constraint = False
8529: stepName = "profile3.Dimensions.AddCircularDiameter"
8530: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
8531: stepName = "profile3.Lines2d.AddBy2Points"
8532: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.04, 0.0, 0), Coordinate(profile3, 0.03, 0.04, 0.0, 1))
8533: stepName = "profile3.ToggleConstruction"
8534: profile3.ToggleConstruction(line6)
8535: stepName = "profile3.Relations2d.AddFix"
8536: profile3.Relations2d.AddFix(line6)
8537: stepName = "profile3.SetAxisOfRevolution"
8538: axis7 = profile3.SetAxisOfRevolution(line6)
8539: stepName = "profile3.End"
8540: validation8 = profile3.[End](1)
8541: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
8542: stepName = "profile3.Visible"
8543: profile3.Visible = False
8544: stepName = "helpers.BodyVolume"
8545: volume9 = BodyVolume(doc)
8546: stepName = "doc.Models.AddFiniteBaseHelix"
8547: array165 = TypedArray("Profile", New Object() {profile3})
8548: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array165, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
8549: stepName = "helpers.CheckFeature"
8550: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X11a"
8552: stepName = "helpers.BasePlane"
8553: plane1 = BasePlane(doc, "XY")
8554: stepName = "doc.ProfileSets.Add"
8555: ps2 = doc.ProfileSets.Add()
8556: stepName = "ps2.Profiles.Add"
8557: profile3 = ps2.Profiles.Add(plane1)
8558: stepName = "profile3.Lines2d.AddBy2Points"
8559: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
8560: stepName = "profile3.Dimensions.Constraint"
8561: profile3.Dimensions.Constraint = False
8562: stepName = "profile3.Dimensions.AddLength"
8563: dimension5 = profile3.Dimensions.AddLength(line4)
8564: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
8565: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
8566: stepName = "profile3.Dimensions.Constraint"
8567: profile3.Dimensions.Constraint = False
8568: stepName = "profile3.Dimensions.AddCircularDiameter"
8569: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
8570: stepName = "profile3.Relations2d.AddKeypoint"
8571: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
8572: stepName = "profile3.Relations2d.AddFix"
8573: profile3.Relations2d.AddFix(line4)
8574: stepName = "profile3.End"
8575: validation8 = profile3.[End](12)
8576: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
8577: stepName = "profile3.Visible"
8578: profile3.Visible = False
8579: stepName = "helpers.BodyVolume"
8580: volume9 = BodyVolume(doc)
8581: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8582: array166 = TypedArray("Profile", New Object() {profile3})
8583: model = doc.Models.AddFiniteExtrudedProtrusion(1, array166, PlaneSide(plane1, 2, 2), 0.03)
8584: stepName = "helpers.CheckFeature"
8585: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8586: stepName = "model.ExtrudedProtrusions.Item"
8587: feature10 = model.ExtrudedProtrusions.Item(1)
8588: stepName = "helpers.BasePlane"
8589: plane11 = BasePlane(doc, "XZ")
8590: stepName = "doc.RefPlanes.AddParallelByDistance"
8591: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 1, 2))
8592: stepName = "doc.ProfileSets.Add"
8593: ps13 = doc.ProfileSets.Add()
8594: stepName = "ps13.Profiles.Add"
8595: profile14 = ps13.Profiles.Add(plane12)
8596: stepName = "profile14.Lines2d.AddBy2Points"
8597: line15 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1))
8598: stepName = "profile14.Lines2d.AddBy2Points"
8599: line16 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1))
8600: stepName = "profile14.Lines2d.AddBy2Points"
8601: line17 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1))
8602: stepName = "profile14.Lines2d.AddBy2Points"
8603: line18 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1))
8604: stepName = "profile14.Relations2d.AddKeypoint"
8605: profile14.Relations2d.AddKeypoint(line15, 1, line16, 0)
8606: stepName = "profile14.Relations2d.AddKeypoint"
8607: profile14.Relations2d.AddKeypoint(line16, 1, line17, 0)
8608: stepName = "profile14.Relations2d.AddKeypoint"
8609: profile14.Relations2d.AddKeypoint(line17, 1, line18, 0)
8610: stepName = "profile14.Relations2d.AddKeypoint"
8611: profile14.Relations2d.AddKeypoint(line18, 1, line15, 0)
8612: stepName = "profile14.Relations2d.AddFix"
8613: profile14.Relations2d.AddFix(line15)
8614: stepName = "profile14.Relations2d.AddFix"
8615: profile14.Relations2d.AddFix(line17)
8616: stepName = "profile14.Dimensions.Constraint"
8617: profile14.Dimensions.Constraint = False
8618: stepName = "profile14.Dimensions.AddLength"
8619: dimension19 = profile14.Dimensions.AddLength(line15)
8620: stepName = "profile14.Dimensions.AddLength"
8621: dimension20 = profile14.Dimensions.AddLength(line16)
8622: stepName = "profile14.End"
8623: validation21 = profile14.[End](12)
8624: If CInt(validation21) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation21))
8625: stepName = "profile14.Visible"
8626: profile14.Visible = False
8627: stepName = "helpers.FaceAt"
8628: face23 = FaceAt(model, 0.0, 0.01, 0.015, 0, 1, 0)
8629: stepName = "helpers.FromToFace"
8630: feature22 = FromToFace(model, "ExtrudedProtrusions", profile14, plane12, face23, PlaneSide(plane12, 1, 1))
            Case "X11b"
8632: stepName = "helpers.BasePlane"
8633: plane1 = BasePlane(doc, "XY")
8634: stepName = "doc.ProfileSets.Add"
8635: ps2 = doc.ProfileSets.Add()
8636: stepName = "ps2.Profiles.Add"
8637: profile3 = ps2.Profiles.Add(plane1)
8638: stepName = "profile3.Lines2d.AddBy2Points"
8639: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
8640: stepName = "profile3.Dimensions.Constraint"
8641: profile3.Dimensions.Constraint = False
8642: stepName = "profile3.Dimensions.AddLength"
8643: dimension5 = profile3.Dimensions.AddLength(line4)
8644: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
8645: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
8646: stepName = "profile3.Dimensions.Constraint"
8647: profile3.Dimensions.Constraint = False
8648: stepName = "profile3.Dimensions.AddCircularDiameter"
8649: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
8650: stepName = "profile3.Relations2d.AddKeypoint"
8651: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
8652: stepName = "profile3.Relations2d.AddFix"
8653: profile3.Relations2d.AddFix(line4)
8654: stepName = "profile3.End"
8655: validation8 = profile3.[End](12)
8656: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
8657: stepName = "profile3.Visible"
8658: profile3.Visible = False
8659: stepName = "helpers.BodyVolume"
8660: volume9 = BodyVolume(doc)
8661: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8662: array167 = TypedArray("Profile", New Object() {profile3})
8663: model = doc.Models.AddFiniteExtrudedProtrusion(1, array167, PlaneSide(plane1, 2, 2), 0.03)
8664: stepName = "helpers.CheckFeature"
8665: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8666: stepName = "model.ExtrudedProtrusions.Item"
8667: feature10 = model.ExtrudedProtrusions.Item(1)
8668: stepName = "helpers.BasePlane"
8669: plane11 = BasePlane(doc, "XZ")
8670: stepName = "doc.RefPlanes.AddParallelByDistance"
8671: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 1, 2))
8672: stepName = "doc.ProfileSets.Add"
8673: ps13 = doc.ProfileSets.Add()
8674: stepName = "ps13.Profiles.Add"
8675: profile14 = ps13.Profiles.Add(plane12)
8676: stepName = "profile14.Lines2d.AddBy2Points"
8677: line15 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1))
8678: stepName = "profile14.Lines2d.AddBy2Points"
8679: line16 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1))
8680: stepName = "profile14.Lines2d.AddBy2Points"
8681: line17 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1))
8682: stepName = "profile14.Lines2d.AddBy2Points"
8683: line18 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1))
8684: stepName = "profile14.Relations2d.AddKeypoint"
8685: profile14.Relations2d.AddKeypoint(line15, 1, line16, 0)
8686: stepName = "profile14.Relations2d.AddKeypoint"
8687: profile14.Relations2d.AddKeypoint(line16, 1, line17, 0)
8688: stepName = "profile14.Relations2d.AddKeypoint"
8689: profile14.Relations2d.AddKeypoint(line17, 1, line18, 0)
8690: stepName = "profile14.Relations2d.AddKeypoint"
8691: profile14.Relations2d.AddKeypoint(line18, 1, line15, 0)
8692: stepName = "profile14.Relations2d.AddFix"
8693: profile14.Relations2d.AddFix(line15)
8694: stepName = "profile14.Relations2d.AddFix"
8695: profile14.Relations2d.AddFix(line17)
8696: stepName = "profile14.Dimensions.Constraint"
8697: profile14.Dimensions.Constraint = False
8698: stepName = "profile14.Dimensions.AddLength"
8699: dimension19 = profile14.Dimensions.AddLength(line15)
8700: stepName = "profile14.Dimensions.AddLength"
8701: dimension20 = profile14.Dimensions.AddLength(line16)
8702: stepName = "profile14.End"
8703: validation21 = profile14.[End](12)
8704: If CInt(validation21) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation21))
8705: stepName = "profile14.Visible"
8706: profile14.Visible = False
8707: stepName = "helpers.FaceAt"
8708: face23 = FaceAt(model, 0.0, 0.0, 0.015, 0, -1, 0)
8709: stepName = "helpers.FromToFace"
8710: feature22 = FromToFace(model, "ExtrudedProtrusions", profile14, plane12, face23, PlaneSide(plane12, 1, 1))
            Case "X12a"
8712: stepName = "helpers.BasePlane"
8713: plane1 = BasePlane(doc, "XY")
8714: stepName = "doc.ProfileSets.Add"
8715: ps2 = doc.ProfileSets.Add()
8716: stepName = "ps2.Profiles.Add"
8717: profile3 = ps2.Profiles.Add(plane1)
8718: stepName = "profile3.Lines2d.AddBy2Points"
8719: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
8720: stepName = "profile3.Lines2d.AddBy2Points"
8721: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
8722: stepName = "profile3.Lines2d.AddBy2Points"
8723: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
8724: stepName = "profile3.Lines2d.AddBy2Points"
8725: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
8726: stepName = "profile3.Relations2d.AddKeypoint"
8727: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8728: stepName = "profile3.Relations2d.AddKeypoint"
8729: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8730: stepName = "profile3.Relations2d.AddKeypoint"
8731: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8732: stepName = "profile3.Relations2d.AddKeypoint"
8733: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8734: stepName = "profile3.Relations2d.AddFix"
8735: profile3.Relations2d.AddFix(line4)
8736: stepName = "profile3.Relations2d.AddFix"
8737: profile3.Relations2d.AddFix(line6)
8738: stepName = "profile3.Dimensions.Constraint"
8739: profile3.Dimensions.Constraint = False
8740: stepName = "profile3.Dimensions.AddLength"
8741: dimension8 = profile3.Dimensions.AddLength(line4)
8742: stepName = "profile3.Dimensions.AddLength"
8743: dimension9 = profile3.Dimensions.AddLength(line5)
8744: stepName = "profile3.End"
8745: validation10 = profile3.[End](12)
8746: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
8747: stepName = "profile3.Visible"
8748: profile3.Visible = False
8749: stepName = "helpers.BodyVolume"
8750: volume11 = BodyVolume(doc)
8751: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8752: array168 = TypedArray("Profile", New Object() {profile3})
8753: model = doc.Models.AddFiniteExtrudedProtrusion(1, array168, PlaneSide(plane1, 2, 2), 0.005)
8754: stepName = "helpers.CheckFeature"
8755: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8756: stepName = "model.ExtrudedProtrusions.Item"
8757: feature12 = model.ExtrudedProtrusions.Item(1)
8758: stepName = "helpers.FaceAt"
8759: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
8760: stepName = "doc.RefPlanes.AddParallelByDistance"
8761: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
8762: stepName = "doc.ProfileSets.Add"
8763: ps15 = doc.ProfileSets.Add()
8764: stepName = "ps15.Profiles.Add"
8765: profile16 = ps15.Profiles.Add(plane14)
8766: stepName = "profile16.Holes2d.Add"
8767: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
8768: stepName = "profile16.End"
8769: validation18 = profile16.[End](1)
8770: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
8771: stepName = "profile16.Visible"
8772: profile16.Visible = False
8773: stepName = "doc.HoleDataCollection.Add"
8774: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
8775: stepName = "helpers.BodyVolume"
8776: volume21 = BodyVolume(doc)
8777: stepName = "model.Holes.AddThroughAll"
8778: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
8779: stepName = "helpers.CheckFeature"
8780: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
8781: stepName = "helpers.BasePlane"
8782: plane22 = BasePlane(doc, "XY")
8783: stepName = "helpers.BodyVolume"
8784: volume24 = BodyVolume(doc)
8785: stepName = "model.Patterns.AddByRectangular"
8786: array169 = TypedArray("Hole", New Object() {hole20})
8787: pattern23 = model.Patterns.AddByRectangular(1, array169, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
8788: stepName = "helpers.CheckFeature"
8789: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "X12b"
8791: stepName = "helpers.BasePlane"
8792: plane1 = BasePlane(doc, "XY")
8793: stepName = "doc.ProfileSets.Add"
8794: ps2 = doc.ProfileSets.Add()
8795: stepName = "ps2.Profiles.Add"
8796: profile3 = ps2.Profiles.Add(plane1)
8797: stepName = "profile3.Lines2d.AddBy2Points"
8798: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
8799: stepName = "profile3.Lines2d.AddBy2Points"
8800: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
8801: stepName = "profile3.Lines2d.AddBy2Points"
8802: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
8803: stepName = "profile3.Lines2d.AddBy2Points"
8804: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
8805: stepName = "profile3.Relations2d.AddKeypoint"
8806: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8807: stepName = "profile3.Relations2d.AddKeypoint"
8808: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8809: stepName = "profile3.Relations2d.AddKeypoint"
8810: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8811: stepName = "profile3.Relations2d.AddKeypoint"
8812: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8813: stepName = "profile3.Relations2d.AddFix"
8814: profile3.Relations2d.AddFix(line4)
8815: stepName = "profile3.Relations2d.AddFix"
8816: profile3.Relations2d.AddFix(line6)
8817: stepName = "profile3.Dimensions.Constraint"
8818: profile3.Dimensions.Constraint = False
8819: stepName = "profile3.Dimensions.AddLength"
8820: dimension8 = profile3.Dimensions.AddLength(line4)
8821: stepName = "profile3.Dimensions.AddLength"
8822: dimension9 = profile3.Dimensions.AddLength(line5)
8823: stepName = "profile3.End"
8824: validation10 = profile3.[End](12)
8825: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
8826: stepName = "profile3.Visible"
8827: profile3.Visible = False
8828: stepName = "helpers.BodyVolume"
8829: volume11 = BodyVolume(doc)
8830: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8831: array170 = TypedArray("Profile", New Object() {profile3})
8832: model = doc.Models.AddFiniteExtrudedProtrusion(1, array170, PlaneSide(plane1, 2, 2), 0.005)
8833: stepName = "helpers.CheckFeature"
8834: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8835: stepName = "model.ExtrudedProtrusions.Item"
8836: feature12 = model.ExtrudedProtrusions.Item(1)
8837: stepName = "helpers.FaceAt"
8838: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
8839: stepName = "doc.RefPlanes.AddParallelByDistance"
8840: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
8841: stepName = "doc.ProfileSets.Add"
8842: ps15 = doc.ProfileSets.Add()
8843: stepName = "ps15.Profiles.Add"
8844: profile16 = ps15.Profiles.Add(plane14)
8845: stepName = "profile16.Holes2d.Add"
8846: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
8847: stepName = "profile16.End"
8848: validation18 = profile16.[End](1)
8849: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
8850: stepName = "profile16.Visible"
8851: profile16.Visible = False
8852: stepName = "doc.HoleDataCollection.Add"
8853: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
8854: stepName = "helpers.BodyVolume"
8855: volume21 = BodyVolume(doc)
8856: stepName = "model.Holes.AddThroughAll"
8857: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
8858: stepName = "helpers.CheckFeature"
8859: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
8860: stepName = "helpers.BasePlane"
8861: plane22 = BasePlane(doc, "XY")
8862: stepName = "helpers.BodyVolume"
8863: volume24 = BodyVolume(doc)
8864: stepName = "model.Patterns.AddByRectangular"
8865: array171 = TypedArray("Hole", New Object() {hole20})
8866: pattern23 = model.Patterns.AddByRectangular(1, array171, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 5)
8867: stepName = "helpers.CheckFeature"
8868: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
8869: stepName = "helpers.CheckHolePattern"
8870: CheckHolePattern(model, 0.004, -0.02, 0.0, 0.0, 0.01)
            Case "X12c"
8872: stepName = "helpers.BasePlane"
8873: plane1 = BasePlane(doc, "XY")
8874: stepName = "doc.ProfileSets.Add"
8875: ps2 = doc.ProfileSets.Add()
8876: stepName = "ps2.Profiles.Add"
8877: profile3 = ps2.Profiles.Add(plane1)
8878: stepName = "profile3.Lines2d.AddBy2Points"
8879: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
8880: stepName = "profile3.Lines2d.AddBy2Points"
8881: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
8882: stepName = "profile3.Lines2d.AddBy2Points"
8883: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
8884: stepName = "profile3.Lines2d.AddBy2Points"
8885: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
8886: stepName = "profile3.Relations2d.AddKeypoint"
8887: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8888: stepName = "profile3.Relations2d.AddKeypoint"
8889: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8890: stepName = "profile3.Relations2d.AddKeypoint"
8891: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8892: stepName = "profile3.Relations2d.AddKeypoint"
8893: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8894: stepName = "profile3.Relations2d.AddFix"
8895: profile3.Relations2d.AddFix(line4)
8896: stepName = "profile3.Relations2d.AddFix"
8897: profile3.Relations2d.AddFix(line6)
8898: stepName = "profile3.Dimensions.Constraint"
8899: profile3.Dimensions.Constraint = False
8900: stepName = "profile3.Dimensions.AddLength"
8901: dimension8 = profile3.Dimensions.AddLength(line4)
8902: stepName = "profile3.Dimensions.AddLength"
8903: dimension9 = profile3.Dimensions.AddLength(line5)
8904: stepName = "profile3.End"
8905: validation10 = profile3.[End](12)
8906: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
8907: stepName = "profile3.Visible"
8908: profile3.Visible = False
8909: stepName = "helpers.BodyVolume"
8910: volume11 = BodyVolume(doc)
8911: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8912: array172 = TypedArray("Profile", New Object() {profile3})
8913: model = doc.Models.AddFiniteExtrudedProtrusion(1, array172, PlaneSide(plane1, 2, 2), 0.005)
8914: stepName = "helpers.CheckFeature"
8915: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8916: stepName = "model.ExtrudedProtrusions.Item"
8917: feature12 = model.ExtrudedProtrusions.Item(1)
8918: stepName = "helpers.FaceAt"
8919: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
8920: stepName = "doc.RefPlanes.AddParallelByDistance"
8921: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
8922: stepName = "doc.ProfileSets.Add"
8923: ps15 = doc.ProfileSets.Add()
8924: stepName = "ps15.Profiles.Add"
8925: profile16 = ps15.Profiles.Add(plane14)
8926: stepName = "profile16.Holes2d.Add"
8927: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
8928: stepName = "profile16.End"
8929: validation18 = profile16.[End](1)
8930: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
8931: stepName = "profile16.Visible"
8932: profile16.Visible = False
8933: stepName = "doc.HoleDataCollection.Add"
8934: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
8935: stepName = "helpers.BodyVolume"
8936: volume21 = BodyVolume(doc)
8937: stepName = "model.Holes.AddThroughAll"
8938: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
8939: stepName = "helpers.CheckFeature"
8940: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
8941: stepName = "helpers.BasePlane"
8942: plane22 = BasePlane(doc, "XY")
8943: stepName = "helpers.BodyVolume"
8944: volume24 = BodyVolume(doc)
8945: stepName = "model.Patterns.AddByRectangular"
8946: array173 = TypedArray("Hole", New Object() {hole20})
8947: pattern23 = model.Patterns.AddByRectangular(1, array173, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 2)
8948: stepName = "helpers.CheckFeature"
8949: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
8950: stepName = "helpers.CheckHolePattern"
8951: CheckHolePattern(model, 0.004, 0.0, 0.02, -0.01, 0.0)
            Case "X13a"
8953: stepName = "helpers.BasePlane"
8954: plane1 = BasePlane(doc, "XZ")
8955: stepName = "doc.ProfileSets.Add"
8956: ps2 = doc.ProfileSets.Add()
8957: stepName = "ps2.Profiles.Add"
8958: profile3 = ps2.Profiles.Add(plane1)
8959: stepName = "profile3.Lines2d.AddBy2Points"
8960: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
8961: stepName = "profile3.Lines2d.AddBy2Points"
8962: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
8963: stepName = "profile3.Lines2d.AddBy2Points"
8964: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
8965: stepName = "profile3.Lines2d.AddBy2Points"
8966: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
8967: stepName = "profile3.Relations2d.AddKeypoint"
8968: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8969: stepName = "profile3.Relations2d.AddKeypoint"
8970: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8971: stepName = "profile3.Relations2d.AddKeypoint"
8972: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8973: stepName = "profile3.Relations2d.AddKeypoint"
8974: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8975: stepName = "profile3.Relations2d.AddFix"
8976: profile3.Relations2d.AddFix(line4)
8977: stepName = "profile3.Relations2d.AddFix"
8978: profile3.Relations2d.AddFix(line6)
8979: stepName = "profile3.Dimensions.Constraint"
8980: profile3.Dimensions.Constraint = False
8981: stepName = "profile3.Dimensions.AddLength"
8982: dimension8 = profile3.Dimensions.AddLength(line4)
8983: stepName = "profile3.Dimensions.AddLength"
8984: dimension9 = profile3.Dimensions.AddLength(line5)
8985: stepName = "profile3.End"
8986: validation10 = profile3.[End](12)
8987: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
8988: stepName = "profile3.Visible"
8989: profile3.Visible = False
8990: stepName = "profile3.Lines2d.AddBy2Points"
8991: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
8992: stepName = "profile3.SetAxisOfRevolution"
8993: axis12 = profile3.SetAxisOfRevolution(axisline11)
8994: stepName = "helpers.BodyVolume"
8995: volume13 = BodyVolume(doc)
8996: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
8997: array174 = TypedArray("Profile", New Object() {profile3})
8998: model = doc.Models.AddFiniteRevolvedProtrusion(1, array174, axis12, 2, 4.71238898038469)
8999: stepName = "helpers.CheckFeature"
9000: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
9001: stepName = "model.RevolvedProtrusions.Item"
9002: feature14 = model.RevolvedProtrusions.Item(1)
            Case "X13b"
9004: stepName = "helpers.BasePlane"
9005: plane1 = BasePlane(doc, "XZ")
9006: stepName = "doc.ProfileSets.Add"
9007: ps2 = doc.ProfileSets.Add()
9008: stepName = "ps2.Profiles.Add"
9009: profile3 = ps2.Profiles.Add(plane1)
9010: stepName = "profile3.Lines2d.AddBy2Points"
9011: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
9012: stepName = "profile3.Lines2d.AddBy2Points"
9013: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
9014: stepName = "profile3.Lines2d.AddBy2Points"
9015: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
9016: stepName = "profile3.Lines2d.AddBy2Points"
9017: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
9018: stepName = "profile3.Relations2d.AddKeypoint"
9019: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
9020: stepName = "profile3.Relations2d.AddKeypoint"
9021: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
9022: stepName = "profile3.Relations2d.AddKeypoint"
9023: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
9024: stepName = "profile3.Relations2d.AddKeypoint"
9025: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
9026: stepName = "profile3.Relations2d.AddFix"
9027: profile3.Relations2d.AddFix(line4)
9028: stepName = "profile3.Relations2d.AddFix"
9029: profile3.Relations2d.AddFix(line6)
9030: stepName = "profile3.Dimensions.Constraint"
9031: profile3.Dimensions.Constraint = False
9032: stepName = "profile3.Dimensions.AddLength"
9033: dimension8 = profile3.Dimensions.AddLength(line4)
9034: stepName = "profile3.Dimensions.AddLength"
9035: dimension9 = profile3.Dimensions.AddLength(line5)
9036: stepName = "profile3.End"
9037: validation10 = profile3.[End](12)
9038: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
9039: stepName = "profile3.Visible"
9040: profile3.Visible = False
9041: stepName = "profile3.Lines2d.AddBy2Points"
9042: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
9043: stepName = "profile3.SetAxisOfRevolution"
9044: axis12 = profile3.SetAxisOfRevolution(axisline11)
9045: stepName = "helpers.BodyVolume"
9046: volume13 = BodyVolume(doc)
9047: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
9048: array175 = TypedArray("Profile", New Object() {profile3})
9049: model = doc.Models.AddFiniteRevolvedProtrusion(1, array175, axis12, 1, 4.71238898038469)
9050: stepName = "helpers.CheckFeature"
9051: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
9052: stepName = "model.RevolvedProtrusions.Item"
9053: feature14 = model.RevolvedProtrusions.Item(1)
            Case "X14a"
9055: stepName = "helpers.BasePlane"
9056: plane1 = BasePlane(doc, "XY")
9057: stepName = "doc.ProfileSets.Add"
9058: ps2 = doc.ProfileSets.Add()
9059: stepName = "ps2.Profiles.Add"
9060: profile3 = ps2.Profiles.Add(plane1)
9061: stepName = "profile3.Lines2d.AddBy2Points"
9062: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
9063: stepName = "profile3.Lines2d.AddBy2Points"
9064: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
9065: stepName = "profile3.Lines2d.AddBy2Points"
9066: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
9067: stepName = "profile3.Lines2d.AddBy2Points"
9068: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
9069: stepName = "profile3.Relations2d.AddKeypoint"
9070: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
9071: stepName = "profile3.Relations2d.AddKeypoint"
9072: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
9073: stepName = "profile3.Relations2d.AddKeypoint"
9074: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
9075: stepName = "profile3.Relations2d.AddKeypoint"
9076: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
9077: stepName = "profile3.Relations2d.AddFix"
9078: profile3.Relations2d.AddFix(line4)
9079: stepName = "profile3.Relations2d.AddFix"
9080: profile3.Relations2d.AddFix(line6)
9081: stepName = "profile3.Dimensions.Constraint"
9082: profile3.Dimensions.Constraint = False
9083: stepName = "profile3.Dimensions.AddLength"
9084: dimension8 = profile3.Dimensions.AddLength(line4)
9085: stepName = "profile3.Dimensions.AddLength"
9086: dimension9 = profile3.Dimensions.AddLength(line5)
9087: stepName = "profile3.End"
9088: validation10 = profile3.[End](12)
9089: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
9090: stepName = "profile3.Visible"
9091: profile3.Visible = False
9092: stepName = "helpers.BodyVolume"
9093: volume11 = BodyVolume(doc)
9094: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9095: array176 = TypedArray("Profile", New Object() {profile3})
9096: model = doc.Models.AddFiniteExtrudedProtrusion(1, array176, PlaneSide(plane1, 2, 2), 0.01)
9097: stepName = "helpers.CheckFeature"
9098: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9099: stepName = "model.ExtrudedProtrusions.Item"
9100: feature12 = model.ExtrudedProtrusions.Item(1)
9101: stepName = "helpers.FaceAt"
9102: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
9103: stepName = "doc.RefPlanes.AddParallelByDistance"
9104: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
9105: stepName = "doc.ProfileSets.Add"
9106: ps15 = doc.ProfileSets.Add()
9107: stepName = "ps15.Profiles.Add"
9108: profile16 = ps15.Profiles.Add(plane14)
9109: stepName = "profile16.Lines2d.AddBy2Points"
9110: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
9111: stepName = "profile16.Lines2d.AddBy2Points"
9112: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
9113: stepName = "profile16.Lines2d.AddBy2Points"
9114: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
9115: stepName = "profile16.Lines2d.AddBy2Points"
9116: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
9117: stepName = "profile16.Relations2d.AddKeypoint"
9118: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
9119: stepName = "profile16.Relations2d.AddKeypoint"
9120: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
9121: stepName = "profile16.Relations2d.AddKeypoint"
9122: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
9123: stepName = "profile16.Relations2d.AddKeypoint"
9124: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
9125: stepName = "profile16.Relations2d.AddFix"
9126: profile16.Relations2d.AddFix(line17)
9127: stepName = "profile16.Relations2d.AddFix"
9128: profile16.Relations2d.AddFix(line19)
9129: stepName = "profile16.Dimensions.Constraint"
9130: profile16.Dimensions.Constraint = False
9131: stepName = "profile16.Dimensions.AddLength"
9132: dimension21 = profile16.Dimensions.AddLength(line17)
9133: stepName = "profile16.Dimensions.AddLength"
9134: dimension22 = profile16.Dimensions.AddLength(line18)
9135: stepName = "profile16.End"
9136: validation23 = profile16.[End](1)
9137: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
9138: stepName = "profile16.Visible"
9139: profile16.Visible = False
9140: stepName = "helpers.BodyVolume"
9141: volume25 = BodyVolume(doc)
9142: stepName = "model.ExtrudedProtrusions.AddFinite"
9143: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
9144: stepName = "helpers.CheckFeature"
9145: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
9146: stepName = "helpers.EdgeAt"
9147: edge26 = EdgeAt(model, -0.0025, 0.0175, 0.0025, 1)
9148: stepName = "helpers.EdgeAt"
9149: edge27 = EdgeAt(model, -0.0025, 0.0175, 0.0075, 1)
9150: stepName = "helpers.EdgeAt"
9151: edge28 = EdgeAt(model, 0.0025, 0.0175, 0.0025, 1)
9152: stepName = "helpers.EdgeAt"
9153: edge29 = EdgeAt(model, 0.0025, 0.0175, 0.0075, 1)
9154: stepName = "helpers.BodyVolume"
9155: volume31 = BodyVolume(doc)
9156: stepName = "model.Rounds.Add"
9157: array177 = TypedArray("Edge", New Object() {edge26, edge27, edge28, edge29})
9158: array178 = TypedArray("Double", New Object() {0.001, 0.001, 0.001, 0.001})
9159: round30 = model.Rounds.Add(4, array177, array178)
9160: stepName = "helpers.CheckFeature"
9161: CheckFeature(doc, round30, volume31, "change", "model.Rounds.Add", False)
9162: stepName = "helpers.BasePlane"
9163: plane32 = BasePlane(doc, "XZ")
9164: stepName = "helpers.BodyVolume"
9165: volume34 = BodyVolume(doc)
9166: stepName = "model.MirrorCopies.Add"
9167: array179 = TypedArray("Object", New Object() {feature24, round30})
9168: mirror33 = model.MirrorCopies.Add(plane32, 2, array179)
9169: stepName = "helpers.CheckFeature"
9170: CheckFeature(doc, mirror33, volume34, "change", "model.MirrorCopies.Add", False)
            Case "X14b"
9172: stepName = "helpers.BasePlane"
9173: plane1 = BasePlane(doc, "XY")
9174: stepName = "doc.ProfileSets.Add"
9175: ps2 = doc.ProfileSets.Add()
9176: stepName = "ps2.Profiles.Add"
9177: profile3 = ps2.Profiles.Add(plane1)
9178: stepName = "profile3.Lines2d.AddBy2Points"
9179: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
9180: stepName = "profile3.Lines2d.AddBy2Points"
9181: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
9182: stepName = "profile3.Lines2d.AddBy2Points"
9183: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
9184: stepName = "profile3.Lines2d.AddBy2Points"
9185: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
9186: stepName = "profile3.Relations2d.AddKeypoint"
9187: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
9188: stepName = "profile3.Relations2d.AddKeypoint"
9189: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
9190: stepName = "profile3.Relations2d.AddKeypoint"
9191: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
9192: stepName = "profile3.Relations2d.AddKeypoint"
9193: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
9194: stepName = "profile3.Relations2d.AddFix"
9195: profile3.Relations2d.AddFix(line4)
9196: stepName = "profile3.Relations2d.AddFix"
9197: profile3.Relations2d.AddFix(line6)
9198: stepName = "profile3.Dimensions.Constraint"
9199: profile3.Dimensions.Constraint = False
9200: stepName = "profile3.Dimensions.AddLength"
9201: dimension8 = profile3.Dimensions.AddLength(line4)
9202: stepName = "profile3.Dimensions.AddLength"
9203: dimension9 = profile3.Dimensions.AddLength(line5)
9204: stepName = "profile3.End"
9205: validation10 = profile3.[End](12)
9206: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
9207: stepName = "profile3.Visible"
9208: profile3.Visible = False
9209: stepName = "helpers.BodyVolume"
9210: volume11 = BodyVolume(doc)
9211: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9212: array180 = TypedArray("Profile", New Object() {profile3})
9213: model = doc.Models.AddFiniteExtrudedProtrusion(1, array180, PlaneSide(plane1, 2, 2), 0.01)
9214: stepName = "helpers.CheckFeature"
9215: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9216: stepName = "model.ExtrudedProtrusions.Item"
9217: feature12 = model.ExtrudedProtrusions.Item(1)
9218: stepName = "helpers.FaceAt"
9219: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
9220: stepName = "doc.RefPlanes.AddParallelByDistance"
9221: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
9222: stepName = "doc.ProfileSets.Add"
9223: ps15 = doc.ProfileSets.Add()
9224: stepName = "ps15.Profiles.Add"
9225: profile16 = ps15.Profiles.Add(plane14)
9226: stepName = "profile16.Lines2d.AddBy2Points"
9227: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
9228: stepName = "profile16.Lines2d.AddBy2Points"
9229: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
9230: stepName = "profile16.Lines2d.AddBy2Points"
9231: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
9232: stepName = "profile16.Lines2d.AddBy2Points"
9233: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
9234: stepName = "profile16.Relations2d.AddKeypoint"
9235: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
9236: stepName = "profile16.Relations2d.AddKeypoint"
9237: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
9238: stepName = "profile16.Relations2d.AddKeypoint"
9239: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
9240: stepName = "profile16.Relations2d.AddKeypoint"
9241: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
9242: stepName = "profile16.Relations2d.AddFix"
9243: profile16.Relations2d.AddFix(line17)
9244: stepName = "profile16.Relations2d.AddFix"
9245: profile16.Relations2d.AddFix(line19)
9246: stepName = "profile16.Dimensions.Constraint"
9247: profile16.Dimensions.Constraint = False
9248: stepName = "profile16.Dimensions.AddLength"
9249: dimension21 = profile16.Dimensions.AddLength(line17)
9250: stepName = "profile16.Dimensions.AddLength"
9251: dimension22 = profile16.Dimensions.AddLength(line18)
9252: stepName = "profile16.End"
9253: validation23 = profile16.[End](1)
9254: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
9255: stepName = "profile16.Visible"
9256: profile16.Visible = False
9257: stepName = "helpers.BodyVolume"
9258: volume25 = BodyVolume(doc)
9259: stepName = "model.ExtrudedProtrusions.AddFinite"
9260: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
9261: stepName = "helpers.CheckFeature"
9262: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
9263: stepName = "helpers.EdgeAt"
9264: edge26 = EdgeAt(model, -0.0025, 0.0175, 0.0025, 1)
9265: stepName = "helpers.EdgeAt"
9266: edge27 = EdgeAt(model, -0.0025, 0.0175, 0.0075, 1)
9267: stepName = "helpers.EdgeAt"
9268: edge28 = EdgeAt(model, 0.0025, 0.0175, 0.0025, 1)
9269: stepName = "helpers.EdgeAt"
9270: edge29 = EdgeAt(model, 0.0025, 0.0175, 0.0075, 1)
9271: stepName = "helpers.BodyVolume"
9272: volume31 = BodyVolume(doc)
9273: stepName = "model.Rounds.Add"
9274: array181 = TypedArray("Edge", New Object() {edge26, edge27, edge28, edge29})
9275: array182 = TypedArray("Double", New Object() {0.001, 0.001, 0.001, 0.001})
9276: round30 = model.Rounds.Add(4, array181, array182)
9277: stepName = "helpers.CheckFeature"
9278: CheckFeature(doc, round30, volume31, "change", "model.Rounds.Add", False)
9279: stepName = "helpers.BasePlane"
9280: plane32 = BasePlane(doc, "XZ")
9281: stepName = "helpers.BodyVolume"
9282: volume34 = BodyVolume(doc)
9283: stepName = "model.MirrorCopies.Add"
9284: array183 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
9285: mirror33 = model.MirrorCopies.Add(plane32, 1, array183)
9286: stepName = "helpers.CheckFeature"
9287: CheckFeature(doc, mirror33, volume34, "add", "model.MirrorCopies.Add", False)
            Case "X15a"
9289: stepName = "helpers.BasePlane"
9290: plane1 = BasePlane(doc, "XY")
9291: stepName = "doc.ProfileSets.Add"
9292: ps2 = doc.ProfileSets.Add()
9293: stepName = "ps2.Profiles.Add"
9294: profile3 = ps2.Profiles.Add(plane1)
9295: stepName = "profile3.Lines2d.AddBy2Points"
9296: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
9297: stepName = "profile3.Lines2d.AddBy2Points"
9298: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
9299: stepName = "profile3.Lines2d.AddBy2Points"
9300: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
9301: stepName = "profile3.Lines2d.AddBy2Points"
9302: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
9303: stepName = "profile3.Relations2d.AddKeypoint"
9304: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
9305: stepName = "profile3.Relations2d.AddKeypoint"
9306: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
9307: stepName = "profile3.Relations2d.AddKeypoint"
9308: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
9309: stepName = "profile3.Relations2d.AddKeypoint"
9310: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
9311: stepName = "profile3.Relations2d.AddFix"
9312: profile3.Relations2d.AddFix(line4)
9313: stepName = "profile3.Relations2d.AddFix"
9314: profile3.Relations2d.AddFix(line6)
9315: stepName = "profile3.Dimensions.Constraint"
9316: profile3.Dimensions.Constraint = False
9317: stepName = "profile3.Dimensions.AddLength"
9318: dimension8 = profile3.Dimensions.AddLength(line4)
9319: stepName = "profile3.Dimensions.AddLength"
9320: dimension9 = profile3.Dimensions.AddLength(line5)
9321: stepName = "profile3.End"
9322: validation10 = profile3.[End](12)
9323: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
9324: stepName = "profile3.Visible"
9325: profile3.Visible = False
9326: stepName = "helpers.BodyVolume"
9327: volume11 = BodyVolume(doc)
9328: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9329: array184 = TypedArray("Profile", New Object() {profile3})
9330: model = doc.Models.AddFiniteExtrudedProtrusion(1, array184, PlaneSide(plane1, 2, 2), 0.01)
9331: stepName = "helpers.CheckFeature"
9332: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9333: stepName = "model.ExtrudedProtrusions.Item"
9334: feature12 = model.ExtrudedProtrusions.Item(1)
9335: stepName = "helpers.EdgeAt"
9336: edge13 = EdgeAt(model, 0.01, 0.0, 0.01, 1)
9337: stepName = "helpers.BodyVolume"
9338: volume15 = BodyVolume(doc)
9339: stepName = "model.Chamfers.AddEqualSetback"
9340: array185 = TypedArray("Edge", New Object() {edge13})
9341: chamfer14 = model.Chamfers.AddEqualSetback(1, array185, 0.001)
9342: stepName = "helpers.CheckFeature"
9343: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
9344: stepName = "helpers.EdgeAt"
9345: edge16 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
9346: stepName = "helpers.BodyVolume"
9347: volume18 = BodyVolume(doc)
9348: stepName = "model.Rounds.Add"
9349: array186 = TypedArray("Edge", New Object() {edge16})
9350: array187 = TypedArray("Double", New Object() {0.002})
9351: round17 = model.Rounds.Add(1, array186, array187)
9352: stepName = "helpers.CheckFeature"
9353: CheckFeature(doc, round17, volume18, "change", "model.Rounds.Add", False)
            Case "X15b"
9355: stepName = "helpers.BasePlane"
9356: plane1 = BasePlane(doc, "XY")
9357: stepName = "doc.ProfileSets.Add"
9358: ps2 = doc.ProfileSets.Add()
9359: stepName = "ps2.Profiles.Add"
9360: profile3 = ps2.Profiles.Add(plane1)
9361: stepName = "profile3.Lines2d.AddBy2Points"
9362: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
9363: stepName = "profile3.Lines2d.AddBy2Points"
9364: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
9365: stepName = "profile3.Lines2d.AddBy2Points"
9366: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
9367: stepName = "profile3.Lines2d.AddBy2Points"
9368: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
9369: stepName = "profile3.Relations2d.AddKeypoint"
9370: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
9371: stepName = "profile3.Relations2d.AddKeypoint"
9372: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
9373: stepName = "profile3.Relations2d.AddKeypoint"
9374: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
9375: stepName = "profile3.Relations2d.AddKeypoint"
9376: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
9377: stepName = "profile3.Relations2d.AddFix"
9378: profile3.Relations2d.AddFix(line4)
9379: stepName = "profile3.Relations2d.AddFix"
9380: profile3.Relations2d.AddFix(line6)
9381: stepName = "profile3.Dimensions.Constraint"
9382: profile3.Dimensions.Constraint = False
9383: stepName = "profile3.Dimensions.AddLength"
9384: dimension8 = profile3.Dimensions.AddLength(line4)
9385: stepName = "profile3.Dimensions.AddLength"
9386: dimension9 = profile3.Dimensions.AddLength(line5)
9387: stepName = "profile3.End"
9388: validation10 = profile3.[End](12)
9389: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
9390: stepName = "profile3.Visible"
9391: profile3.Visible = False
9392: stepName = "helpers.BodyVolume"
9393: volume11 = BodyVolume(doc)
9394: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9395: array188 = TypedArray("Profile", New Object() {profile3})
9396: model = doc.Models.AddFiniteExtrudedProtrusion(1, array188, PlaneSide(plane1, 2, 2), 0.01)
9397: stepName = "helpers.CheckFeature"
9398: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9399: stepName = "model.ExtrudedProtrusions.Item"
9400: feature12 = model.ExtrudedProtrusions.Item(1)
9401: stepName = "helpers.EdgeAt"
9402: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
9403: stepName = "helpers.BodyVolume"
9404: volume15 = BodyVolume(doc)
9405: stepName = "model.Rounds.Add"
9406: array189 = TypedArray("Edge", New Object() {edge13})
9407: array190 = TypedArray("Double", New Object() {0.002})
9408: round14 = model.Rounds.Add(1, array189, array190)
9409: stepName = "helpers.CheckFeature"
9410: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "E01a"
9412: stepName = "helpers.BasePlane"
9413: plane1 = BasePlane(doc, "XY")
9414: stepName = "doc.RefPlanes.AddParallelByDistance"
9415: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
9416: stepName = "helpers.BasePlane"
9417: plane3 = BasePlane(doc, "XY")
9418: stepName = "doc.RefPlanes.AddParallelByDistance"
9419: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
9420: stepName = "helpers.BasePlane"
9421: plane5 = BasePlane(doc, "XY")
9422: stepName = "doc.ProfileSets.Add"
9423: ps6 = doc.ProfileSets.Add()
9424: stepName = "ps6.Profiles.Add"
9425: profile7 = ps6.Profiles.Add(plane5)
9426: stepName = "profile7.Lines2d.AddBy2Points"
9427: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
9428: stepName = "profile7.Lines2d.AddBy2Points"
9429: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
9430: stepName = "profile7.Lines2d.AddBy2Points"
9431: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
9432: stepName = "profile7.Lines2d.AddBy2Points"
9433: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
9434: stepName = "profile7.Relations2d.AddKeypoint"
9435: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
9436: stepName = "profile7.Relations2d.AddKeypoint"
9437: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
9438: stepName = "profile7.Relations2d.AddKeypoint"
9439: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
9440: stepName = "profile7.Relations2d.AddKeypoint"
9441: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
9442: stepName = "profile7.Relations2d.AddFix"
9443: profile7.Relations2d.AddFix(line8)
9444: stepName = "profile7.Relations2d.AddFix"
9445: profile7.Relations2d.AddFix(line10)
9446: stepName = "profile7.Dimensions.Constraint"
9447: profile7.Dimensions.Constraint = False
9448: stepName = "profile7.Dimensions.AddLength"
9449: dimension12 = profile7.Dimensions.AddLength(line8)
9450: stepName = "profile7.Dimensions.AddLength"
9451: dimension13 = profile7.Dimensions.AddLength(line9)
9452: stepName = "profile7.End"
9453: validation14 = profile7.[End](12)
9454: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
9455: stepName = "profile7.Visible"
9456: profile7.Visible = False
9457: stepName = "helpers.BodyVolume"
9458: volume15 = BodyVolume(doc)
9459: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9460: array191 = TypedArray("Profile", New Object() {profile7})
9461: model = doc.Models.AddFiniteExtrudedProtrusion(1, array191, PlaneSide(plane5, 2, 2), 0.01)
9462: stepName = "helpers.CheckFeature"
9463: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9464: stepName = "model.ExtrudedProtrusions.Item"
9465: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01b"
9467: stepName = "helpers.BasePlane"
9468: plane1 = BasePlane(doc, "XY")
9469: stepName = "doc.RefPlanes.AddParallelByDistance"
9470: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
9471: stepName = "helpers.BasePlane"
9472: plane3 = BasePlane(doc, "XY")
9473: stepName = "doc.RefPlanes.AddParallelByDistance"
9474: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
9475: stepName = "helpers.BasePlane"
9476: plane5 = BasePlane(doc, "XY")
9477: stepName = "doc.ProfileSets.Add"
9478: ps6 = doc.ProfileSets.Add()
9479: stepName = "ps6.Profiles.Add"
9480: profile7 = ps6.Profiles.Add(plane5)
9481: stepName = "profile7.Lines2d.AddBy2Points"
9482: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
9483: stepName = "profile7.Lines2d.AddBy2Points"
9484: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
9485: stepName = "profile7.Lines2d.AddBy2Points"
9486: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
9487: stepName = "profile7.Lines2d.AddBy2Points"
9488: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
9489: stepName = "profile7.Relations2d.AddKeypoint"
9490: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
9491: stepName = "profile7.Relations2d.AddKeypoint"
9492: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
9493: stepName = "profile7.Relations2d.AddKeypoint"
9494: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
9495: stepName = "profile7.Relations2d.AddKeypoint"
9496: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
9497: stepName = "profile7.Relations2d.AddFix"
9498: profile7.Relations2d.AddFix(line8)
9499: stepName = "profile7.Relations2d.AddFix"
9500: profile7.Relations2d.AddFix(line10)
9501: stepName = "profile7.Dimensions.Constraint"
9502: profile7.Dimensions.Constraint = False
9503: stepName = "profile7.Dimensions.AddLength"
9504: dimension12 = profile7.Dimensions.AddLength(line8)
9505: stepName = "profile7.Dimensions.AddLength"
9506: dimension13 = profile7.Dimensions.AddLength(line9)
9507: stepName = "profile7.End"
9508: validation14 = profile7.[End](12)
9509: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
9510: stepName = "profile7.Visible"
9511: profile7.Visible = False
9512: stepName = "helpers.BodyVolume"
9513: volume15 = BodyVolume(doc)
9514: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9515: array192 = TypedArray("Profile", New Object() {profile7})
9516: model = doc.Models.AddFiniteExtrudedProtrusion(1, array192, PlaneSide(plane5, 2, 3), 0.01)
9517: stepName = "helpers.CheckFeature"
9518: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9519: stepName = "model.ExtrudedProtrusions.Item"
9520: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01c"
9522: stepName = "helpers.BasePlane"
9523: plane1 = BasePlane(doc, "XY")
9524: stepName = "doc.RefPlanes.AddParallelByDistance"
9525: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
9526: stepName = "helpers.BasePlane"
9527: plane3 = BasePlane(doc, "XY")
9528: stepName = "doc.RefPlanes.AddParallelByDistance"
9529: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
9530: stepName = "helpers.BasePlane"
9531: plane5 = BasePlane(doc, "XY")
9532: stepName = "doc.ProfileSets.Add"
9533: ps6 = doc.ProfileSets.Add()
9534: stepName = "ps6.Profiles.Add"
9535: profile7 = ps6.Profiles.Add(plane5)
9536: stepName = "profile7.Lines2d.AddBy2Points"
9537: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
9538: stepName = "profile7.Lines2d.AddBy2Points"
9539: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
9540: stepName = "profile7.Lines2d.AddBy2Points"
9541: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
9542: stepName = "profile7.Lines2d.AddBy2Points"
9543: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
9544: stepName = "profile7.Relations2d.AddKeypoint"
9545: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
9546: stepName = "profile7.Relations2d.AddKeypoint"
9547: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
9548: stepName = "profile7.Relations2d.AddKeypoint"
9549: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
9550: stepName = "profile7.Relations2d.AddKeypoint"
9551: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
9552: stepName = "profile7.Relations2d.AddFix"
9553: profile7.Relations2d.AddFix(line8)
9554: stepName = "profile7.Relations2d.AddFix"
9555: profile7.Relations2d.AddFix(line10)
9556: stepName = "profile7.Dimensions.Constraint"
9557: profile7.Dimensions.Constraint = False
9558: stepName = "profile7.Dimensions.AddLength"
9559: dimension12 = profile7.Dimensions.AddLength(line8)
9560: stepName = "profile7.Dimensions.AddLength"
9561: dimension13 = profile7.Dimensions.AddLength(line9)
9562: stepName = "profile7.End"
9563: validation14 = profile7.[End](12)
9564: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
9565: stepName = "profile7.Visible"
9566: profile7.Visible = False
9567: stepName = "helpers.BodyVolume"
9568: volume15 = BodyVolume(doc)
9569: stepName = "helpers.ExtrudeTwoSided"
9570: model = ExtrudeTwoSided(doc, profile7, 0.01, 0.004)
9571: stepName = "helpers.CheckFeature"
9572: CheckFeature(doc, model, volume15, "add", "two-sided extrusion", True)
9573: stepName = "model.ExtrudedProtrusions.Item"
9574: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01d"
9576: stepName = "helpers.BasePlane"
9577: plane1 = BasePlane(doc, "XY")
9578: stepName = "doc.RefPlanes.AddParallelByDistance"
9579: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
9580: stepName = "helpers.BasePlane"
9581: plane3 = BasePlane(doc, "XY")
9582: stepName = "doc.RefPlanes.AddParallelByDistance"
9583: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
9584: stepName = "helpers.BasePlane"
9585: plane5 = BasePlane(doc, "XY")
9586: stepName = "doc.ProfileSets.Add"
9587: ps6 = doc.ProfileSets.Add()
9588: stepName = "ps6.Profiles.Add"
9589: profile7 = ps6.Profiles.Add(plane5)
9590: stepName = "profile7.Lines2d.AddBy2Points"
9591: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
9592: stepName = "profile7.Lines2d.AddBy2Points"
9593: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
9594: stepName = "profile7.Lines2d.AddBy2Points"
9595: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
9596: stepName = "profile7.Lines2d.AddBy2Points"
9597: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
9598: stepName = "profile7.Relations2d.AddKeypoint"
9599: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
9600: stepName = "profile7.Relations2d.AddKeypoint"
9601: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
9602: stepName = "profile7.Relations2d.AddKeypoint"
9603: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
9604: stepName = "profile7.Relations2d.AddKeypoint"
9605: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
9606: stepName = "profile7.Relations2d.AddFix"
9607: profile7.Relations2d.AddFix(line8)
9608: stepName = "profile7.Relations2d.AddFix"
9609: profile7.Relations2d.AddFix(line10)
9610: stepName = "profile7.Dimensions.Constraint"
9611: profile7.Dimensions.Constraint = False
9612: stepName = "profile7.Dimensions.AddLength"
9613: dimension12 = profile7.Dimensions.AddLength(line8)
9614: stepName = "profile7.Dimensions.AddLength"
9615: dimension13 = profile7.Dimensions.AddLength(line9)
9616: stepName = "profile7.End"
9617: validation14 = profile7.[End](12)
9618: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
9619: stepName = "profile7.Visible"
9620: profile7.Visible = False
9621: stepName = "helpers.BasePlane"
9622: plane15 = BasePlane(doc, "XY")
9623: stepName = "doc.RefPlanes.AddParallelByDistance"
9624: plane16 = doc.RefPlanes.AddParallelByDistance(plane15, 0.012, PlaneSide(plane15, 2, 2))
9625: stepName = "helpers.BodyVolume"
9626: volume17 = BodyVolume(doc)
9627: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9628: array193 = TypedArray("Profile", New Object() {profile7})
9629: model = doc.Models.AddFiniteExtrudedProtrusion(1, array193, PlaneSide(plane5, 2, 2), 0.01, System.Reflection.Missing.Value, System.Reflection.Missing.Value, plane5, plane16)
9630: stepName = "helpers.CheckFeature"
9631: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9632: stepName = "model.ExtrudedProtrusions.Item"
9633: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "E01e"
9635: stepName = "helpers.BasePlane"
9636: plane1 = BasePlane(doc, "XY")
9637: stepName = "doc.RefPlanes.AddParallelByDistance"
9638: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
9639: stepName = "helpers.BasePlane"
9640: plane3 = BasePlane(doc, "XY")
9641: stepName = "doc.RefPlanes.AddParallelByDistance"
9642: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
9643: stepName = "helpers.BasePlane"
9644: plane5 = BasePlane(doc, "XY")
9645: stepName = "doc.ProfileSets.Add"
9646: ps6 = doc.ProfileSets.Add()
9647: stepName = "ps6.Profiles.Add"
9648: profile7 = ps6.Profiles.Add(plane5)
9649: stepName = "profile7.Lines2d.AddBy2Points"
9650: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
9651: stepName = "profile7.Lines2d.AddBy2Points"
9652: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
9653: stepName = "profile7.Lines2d.AddBy2Points"
9654: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
9655: stepName = "profile7.Lines2d.AddBy2Points"
9656: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
9657: stepName = "profile7.Relations2d.AddKeypoint"
9658: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
9659: stepName = "profile7.Relations2d.AddKeypoint"
9660: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
9661: stepName = "profile7.Relations2d.AddKeypoint"
9662: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
9663: stepName = "profile7.Relations2d.AddKeypoint"
9664: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
9665: stepName = "profile7.Relations2d.AddFix"
9666: profile7.Relations2d.AddFix(line8)
9667: stepName = "profile7.Relations2d.AddFix"
9668: profile7.Relations2d.AddFix(line10)
9669: stepName = "profile7.Dimensions.Constraint"
9670: profile7.Dimensions.Constraint = False
9671: stepName = "profile7.Dimensions.AddLength"
9672: dimension12 = profile7.Dimensions.AddLength(line8)
9673: stepName = "profile7.Dimensions.AddLength"
9674: dimension13 = profile7.Dimensions.AddLength(line9)
9675: stepName = "profile7.End"
9676: validation14 = profile7.[End](12)
9677: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
9678: stepName = "profile7.Visible"
9679: profile7.Visible = False
9680: stepName = "helpers.BasePlane"
9681: plane15 = BasePlane(doc, "XY")
9682: stepName = "doc.RefPlanes.AddParallelByDistance"
9683: plane16 = doc.RefPlanes.AddParallelByDistance(plane15, 0.012, PlaneSide(plane15, 2, 2))
9684: stepName = "helpers.BasePlane"
9685: plane17 = BasePlane(doc, "XY")
9686: stepName = "doc.RefPlanes.AddParallelByDistance"
9687: plane18 = doc.RefPlanes.AddParallelByDistance(plane17, 0.003, PlaneSide(plane17, 2, 1))
9688: stepName = "helpers.BodyVolume"
9689: volume19 = BodyVolume(doc)
9690: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9691: array194 = TypedArray("Profile", New Object() {profile7})
9692: model = doc.Models.AddFiniteExtrudedProtrusion(1, array194, PlaneSide(plane5, 2, 2), 0.01, System.Reflection.Missing.Value, System.Reflection.Missing.Value, plane18, plane16)
9693: stepName = "helpers.CheckFeature"
9694: CheckFeature(doc, model, volume19, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9695: stepName = "model.ExtrudedProtrusions.Item"
9696: feature20 = model.ExtrudedProtrusions.Item(1)
            Case "E01f"
9698: stepName = "helpers.BasePlane"
9699: plane1 = BasePlane(doc, "XY")
9700: stepName = "doc.RefPlanes.AddParallelByDistance"
9701: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
9702: stepName = "helpers.BasePlane"
9703: plane3 = BasePlane(doc, "XY")
9704: stepName = "doc.RefPlanes.AddParallelByDistance"
9705: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
9706: stepName = "helpers.BasePlane"
9707: plane5 = BasePlane(doc, "XY")
9708: stepName = "doc.ProfileSets.Add"
9709: ps6 = doc.ProfileSets.Add()
9710: stepName = "ps6.Profiles.Add"
9711: profile7 = ps6.Profiles.Add(plane5)
9712: stepName = "profile7.Lines2d.AddBy2Points"
9713: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
9714: stepName = "profile7.Lines2d.AddBy2Points"
9715: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
9716: stepName = "profile7.Lines2d.AddBy2Points"
9717: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
9718: stepName = "profile7.Lines2d.AddBy2Points"
9719: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
9720: stepName = "profile7.Relations2d.AddKeypoint"
9721: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
9722: stepName = "profile7.Relations2d.AddKeypoint"
9723: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
9724: stepName = "profile7.Relations2d.AddKeypoint"
9725: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
9726: stepName = "profile7.Relations2d.AddKeypoint"
9727: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
9728: stepName = "profile7.Relations2d.AddFix"
9729: profile7.Relations2d.AddFix(line8)
9730: stepName = "profile7.Relations2d.AddFix"
9731: profile7.Relations2d.AddFix(line10)
9732: stepName = "profile7.Dimensions.Constraint"
9733: profile7.Dimensions.Constraint = False
9734: stepName = "profile7.Dimensions.AddLength"
9735: dimension12 = profile7.Dimensions.AddLength(line8)
9736: stepName = "profile7.Dimensions.AddLength"
9737: dimension13 = profile7.Dimensions.AddLength(line9)
9738: stepName = "profile7.End"
9739: validation14 = profile7.[End](12)
9740: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
9741: stepName = "profile7.Visible"
9742: profile7.Visible = False
9743: stepName = "helpers.BodyVolume"
9744: volume15 = BodyVolume(doc)
9745: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9746: array195 = TypedArray("Profile", New Object() {profile7})
9747: model = doc.Models.AddFiniteExtrudedProtrusion(1, array195, PlaneSide(plane5, 2, 2), 0.01)
9748: stepName = "helpers.CheckFeature"
9749: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9750: stepName = "model.ExtrudedProtrusions.Item"
9751: feature16 = model.ExtrudedProtrusions.Item(1)
9752: stepName = "helpers.BodyVolume"
9753: volume17 = BodyVolume(doc)
9754: stepName = "helpers.TaperExtrusion"
9755: TaperExtrusion(doc, feature16, 0.08726646259971647, True)
9756: stepName = "helpers.CheckFeature"
9757: CheckFeature(doc, model, volume17, "change", "taper", True)
            Case "E02a"
9759: stepName = "helpers.BasePlane"
9760: plane1 = BasePlane(doc, "XY")
9761: stepName = "doc.ProfileSets.Add"
9762: ps2 = doc.ProfileSets.Add()
9763: stepName = "ps2.Profiles.Add"
9764: profile3 = ps2.Profiles.Add(plane1)
9765: stepName = "profile3.Lines2d.AddBy2Points"
9766: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
9767: stepName = "profile3.Lines2d.AddBy2Points"
9768: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
9769: stepName = "profile3.Lines2d.AddBy2Points"
9770: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
9771: stepName = "profile3.Lines2d.AddBy2Points"
9772: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
9773: stepName = "profile3.Relations2d.AddKeypoint"
9774: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
9775: stepName = "profile3.Relations2d.AddKeypoint"
9776: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
9777: stepName = "profile3.Relations2d.AddKeypoint"
9778: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
9779: stepName = "profile3.Relations2d.AddKeypoint"
9780: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
9781: stepName = "profile3.Relations2d.AddFix"
9782: profile3.Relations2d.AddFix(line4)
9783: stepName = "profile3.Relations2d.AddFix"
9784: profile3.Relations2d.AddFix(line6)
9785: stepName = "profile3.Dimensions.Constraint"
9786: profile3.Dimensions.Constraint = False
9787: stepName = "profile3.Dimensions.AddLength"
9788: dimension8 = profile3.Dimensions.AddLength(line4)
9789: stepName = "profile3.Dimensions.AddLength"
9790: dimension9 = profile3.Dimensions.AddLength(line5)
9791: stepName = "profile3.End"
9792: validation10 = profile3.[End](12)
9793: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
9794: stepName = "profile3.Visible"
9795: profile3.Visible = False
9796: stepName = "helpers.BodyVolume"
9797: volume11 = BodyVolume(doc)
9798: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9799: array196 = TypedArray("Profile", New Object() {profile3})
9800: model = doc.Models.AddFiniteExtrudedProtrusion(1, array196, PlaneSide(plane1, 2, 2), 0.01)
9801: stepName = "helpers.CheckFeature"
9802: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9803: stepName = "model.ExtrudedProtrusions.Item"
9804: feature12 = model.ExtrudedProtrusions.Item(1)
9805: stepName = "helpers.BasePlane"
9806: plane13 = BasePlane(doc, "XY")
9807: stepName = "doc.ProfileSets.Add"
9808: ps14 = doc.ProfileSets.Add()
9809: stepName = "ps14.Profiles.Add"
9810: profile15 = ps14.Profiles.Add(plane13)
9811: stepName = "profile15.Circles2d.AddByCenterRadius"
9812: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
9813: stepName = "profile15.Relations2d.AddFix"
9814: profile15.Relations2d.AddFix(circle16)
9815: stepName = "profile15.Dimensions.Constraint"
9816: profile15.Dimensions.Constraint = False
9817: stepName = "profile15.Dimensions.AddCircularDiameter"
9818: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
9819: stepName = "profile15.End"
9820: validation18 = profile15.[End](12)
9821: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
9822: stepName = "profile15.Visible"
9823: profile15.Visible = False
9824: stepName = "helpers.NewBody"
9825: NewBody(doc, "Body3")
9826: stepName = "helpers.BodyVolume"
9827: volume19 = BodyVolume(doc)
9828: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9829: array197 = TypedArray("Profile", New Object() {profile15})
9830: model = doc.Models.AddFiniteExtrudedProtrusion(1, array197, PlaneSide(plane13, 2, 2), 0.015)
9831: stepName = "helpers.CheckFeature"
9832: CheckFeature(doc, model, volume19, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
            Case "E02b"
9834: stepName = "helpers.BasePlane"
9835: plane1 = BasePlane(doc, "XY")
9836: stepName = "doc.ProfileSets.Add"
9837: ps2 = doc.ProfileSets.Add()
9838: stepName = "ps2.Profiles.Add"
9839: profile3 = ps2.Profiles.Add(plane1)
9840: stepName = "profile3.Lines2d.AddBy2Points"
9841: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
9842: stepName = "profile3.Lines2d.AddBy2Points"
9843: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
9844: stepName = "profile3.Lines2d.AddBy2Points"
9845: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
9846: stepName = "profile3.Lines2d.AddBy2Points"
9847: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
9848: stepName = "profile3.Relations2d.AddKeypoint"
9849: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
9850: stepName = "profile3.Relations2d.AddKeypoint"
9851: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
9852: stepName = "profile3.Relations2d.AddKeypoint"
9853: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
9854: stepName = "profile3.Relations2d.AddKeypoint"
9855: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
9856: stepName = "profile3.Relations2d.AddFix"
9857: profile3.Relations2d.AddFix(line4)
9858: stepName = "profile3.Relations2d.AddFix"
9859: profile3.Relations2d.AddFix(line6)
9860: stepName = "profile3.Dimensions.Constraint"
9861: profile3.Dimensions.Constraint = False
9862: stepName = "profile3.Dimensions.AddLength"
9863: dimension8 = profile3.Dimensions.AddLength(line4)
9864: stepName = "profile3.Dimensions.AddLength"
9865: dimension9 = profile3.Dimensions.AddLength(line5)
9866: stepName = "profile3.End"
9867: validation10 = profile3.[End](12)
9868: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
9869: stepName = "profile3.Visible"
9870: profile3.Visible = False
9871: stepName = "helpers.BodyVolume"
9872: volume11 = BodyVolume(doc)
9873: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9874: array198 = TypedArray("Profile", New Object() {profile3})
9875: model = doc.Models.AddFiniteExtrudedProtrusion(1, array198, PlaneSide(plane1, 2, 2), 0.01)
9876: stepName = "helpers.CheckFeature"
9877: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9878: stepName = "model.ExtrudedProtrusions.Item"
9879: feature12 = model.ExtrudedProtrusions.Item(1)
9880: stepName = "helpers.BasePlane"
9881: plane13 = BasePlane(doc, "XY")
9882: stepName = "doc.ProfileSets.Add"
9883: ps14 = doc.ProfileSets.Add()
9884: stepName = "ps14.Profiles.Add"
9885: profile15 = ps14.Profiles.Add(plane13)
9886: stepName = "profile15.Circles2d.AddByCenterRadius"
9887: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
9888: stepName = "profile15.Relations2d.AddFix"
9889: profile15.Relations2d.AddFix(circle16)
9890: stepName = "profile15.Dimensions.Constraint"
9891: profile15.Dimensions.Constraint = False
9892: stepName = "profile15.Dimensions.AddCircularDiameter"
9893: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
9894: stepName = "profile15.End"
9895: validation18 = profile15.[End](12)
9896: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
9897: stepName = "profile15.Visible"
9898: profile15.Visible = False
9899: stepName = "helpers.BodyVolume"
9900: volume20 = BodyVolume(doc)
9901: stepName = "model.ExtrudedProtrusions.AddFinite"
9902: feature19 = model.ExtrudedProtrusions.AddFinite(profile15, 1, PlaneSide(plane13, 2, 2), 0.015)
9903: stepName = "helpers.CheckFeature"
9904: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "E02c"
9906: stepName = "helpers.BasePlane"
9907: plane1 = BasePlane(doc, "XY")
9908: stepName = "doc.ProfileSets.Add"
9909: ps2 = doc.ProfileSets.Add()
9910: stepName = "ps2.Profiles.Add"
9911: profile3 = ps2.Profiles.Add(plane1)
9912: stepName = "profile3.Lines2d.AddBy2Points"
9913: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
9914: stepName = "profile3.Lines2d.AddBy2Points"
9915: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
9916: stepName = "profile3.Lines2d.AddBy2Points"
9917: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
9918: stepName = "profile3.Lines2d.AddBy2Points"
9919: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
9920: stepName = "profile3.Relations2d.AddKeypoint"
9921: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
9922: stepName = "profile3.Relations2d.AddKeypoint"
9923: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
9924: stepName = "profile3.Relations2d.AddKeypoint"
9925: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
9926: stepName = "profile3.Relations2d.AddKeypoint"
9927: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
9928: stepName = "profile3.Relations2d.AddFix"
9929: profile3.Relations2d.AddFix(line4)
9930: stepName = "profile3.Relations2d.AddFix"
9931: profile3.Relations2d.AddFix(line6)
9932: stepName = "profile3.Dimensions.Constraint"
9933: profile3.Dimensions.Constraint = False
9934: stepName = "profile3.Dimensions.AddLength"
9935: dimension8 = profile3.Dimensions.AddLength(line4)
9936: stepName = "profile3.Dimensions.AddLength"
9937: dimension9 = profile3.Dimensions.AddLength(line5)
9938: stepName = "profile3.End"
9939: validation10 = profile3.[End](12)
9940: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
9941: stepName = "profile3.Visible"
9942: profile3.Visible = False
9943: stepName = "helpers.BodyVolume"
9944: volume11 = BodyVolume(doc)
9945: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9946: array199 = TypedArray("Profile", New Object() {profile3})
9947: model = doc.Models.AddFiniteExtrudedProtrusion(1, array199, PlaneSide(plane1, 2, 2), 0.01)
9948: stepName = "helpers.CheckFeature"
9949: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9950: stepName = "model.ExtrudedProtrusions.Item"
9951: feature12 = model.ExtrudedProtrusions.Item(1)
9952: stepName = "helpers.BasePlane"
9953: plane13 = BasePlane(doc, "XY")
9954: stepName = "doc.ProfileSets.Add"
9955: ps14 = doc.ProfileSets.Add()
9956: stepName = "ps14.Profiles.Add"
9957: profile15 = ps14.Profiles.Add(plane13)
9958: stepName = "profile15.Circles2d.AddByCenterRadius"
9959: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
9960: stepName = "profile15.Relations2d.AddFix"
9961: profile15.Relations2d.AddFix(circle16)
9962: stepName = "profile15.Dimensions.Constraint"
9963: profile15.Dimensions.Constraint = False
9964: stepName = "profile15.Dimensions.AddCircularDiameter"
9965: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
9966: stepName = "profile15.End"
9967: validation18 = profile15.[End](12)
9968: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
9969: stepName = "profile15.Visible"
9970: profile15.Visible = False
9971: stepName = "helpers.BodyVolume"
9972: volume20 = BodyVolume(doc)
9973: stepName = "model.ExtrudedCutouts.AddFinite"
9974: feature19 = model.ExtrudedCutouts.AddFinite(profile15, 1, PlaneSide(plane13, 2, 2), 0.015)
9975: stepName = "helpers.CheckFeature"
9976: CheckFeature(doc, feature19, volume20, "change", "model.ExtrudedCutouts.AddFinite", False)
            Case "E02d"
9978: stepName = "helpers.BasePlane"
9979: plane1 = BasePlane(doc, "XY")
9980: stepName = "doc.ProfileSets.Add"
9981: ps2 = doc.ProfileSets.Add()
9982: stepName = "ps2.Profiles.Add"
9983: profile3 = ps2.Profiles.Add(plane1)
9984: stepName = "profile3.Lines2d.AddBy2Points"
9985: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
9986: stepName = "profile3.Lines2d.AddBy2Points"
9987: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
9988: stepName = "profile3.Lines2d.AddBy2Points"
9989: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
9990: stepName = "profile3.Lines2d.AddBy2Points"
9991: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
9992: stepName = "profile3.Relations2d.AddKeypoint"
9993: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
9994: stepName = "profile3.Relations2d.AddKeypoint"
9995: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
9996: stepName = "profile3.Relations2d.AddKeypoint"
9997: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
9998: stepName = "profile3.Relations2d.AddKeypoint"
9999: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10000: stepName = "profile3.Relations2d.AddFix"
10001: profile3.Relations2d.AddFix(line4)
10002: stepName = "profile3.Relations2d.AddFix"
10003: profile3.Relations2d.AddFix(line6)
10004: stepName = "profile3.Dimensions.Constraint"
10005: profile3.Dimensions.Constraint = False
10006: stepName = "profile3.Dimensions.AddLength"
10007: dimension8 = profile3.Dimensions.AddLength(line4)
10008: stepName = "profile3.Dimensions.AddLength"
10009: dimension9 = profile3.Dimensions.AddLength(line5)
10010: stepName = "profile3.End"
10011: validation10 = profile3.[End](12)
10012: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10013: stepName = "profile3.Visible"
10014: profile3.Visible = False
10015: stepName = "helpers.BodyVolume"
10016: volume11 = BodyVolume(doc)
10017: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10018: array200 = TypedArray("Profile", New Object() {profile3})
10019: model = doc.Models.AddFiniteExtrudedProtrusion(1, array200, PlaneSide(plane1, 2, 2), 0.01)
10020: stepName = "helpers.CheckFeature"
10021: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10022: stepName = "model.ExtrudedProtrusions.Item"
10023: feature12 = model.ExtrudedProtrusions.Item(1)
10024: stepName = "helpers.BasePlane"
10025: plane13 = BasePlane(doc, "XY")
10026: stepName = "doc.ProfileSets.Add"
10027: ps14 = doc.ProfileSets.Add()
10028: stepName = "ps14.Profiles.Add"
10029: profile15 = ps14.Profiles.Add(plane13)
10030: stepName = "profile15.Circles2d.AddByCenterRadius"
10031: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
10032: stepName = "profile15.Relations2d.AddFix"
10033: profile15.Relations2d.AddFix(circle16)
10034: stepName = "profile15.Dimensions.Constraint"
10035: profile15.Dimensions.Constraint = False
10036: stepName = "profile15.Dimensions.AddCircularDiameter"
10037: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
10038: stepName = "profile15.End"
10039: validation18 = profile15.[End](12)
10040: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
10041: stepName = "profile15.Visible"
10042: profile15.Visible = False
10043: stepName = "helpers.NewBody"
10044: NewBody(doc, "Body3")
10045: stepName = "helpers.BodyVolume"
10046: volume19 = BodyVolume(doc)
10047: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10048: array201 = TypedArray("Profile", New Object() {profile15})
10049: model = doc.Models.AddFiniteExtrudedProtrusion(1, array201, PlaneSide(plane13, 2, 2), 0.015)
10050: stepName = "helpers.CheckFeature"
10051: CheckFeature(doc, model, volume19, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10052: stepName = "helpers.BodyVolume"
10053: volume20 = BodyVolume(doc)
10054: stepName = "helpers.IntersectBodies"
10055: IntersectBodies(doc, 1, 2)
10056: stepName = "helpers.CheckFeature"
10057: CheckFeature(doc, model, volume20, "change", "intersect", True)
            Case "E02e"
10059: stepName = "helpers.BasePlane"
10060: plane1 = BasePlane(doc, "XY")
10061: stepName = "doc.ProfileSets.Add"
10062: ps2 = doc.ProfileSets.Add()
10063: stepName = "ps2.Profiles.Add"
10064: profile3 = ps2.Profiles.Add(plane1)
10065: stepName = "profile3.Lines2d.AddBy2Points"
10066: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
10067: stepName = "profile3.Lines2d.AddBy2Points"
10068: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
10069: stepName = "profile3.Lines2d.AddBy2Points"
10070: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
10071: stepName = "profile3.Lines2d.AddBy2Points"
10072: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
10073: stepName = "profile3.Relations2d.AddKeypoint"
10074: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10075: stepName = "profile3.Relations2d.AddKeypoint"
10076: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10077: stepName = "profile3.Relations2d.AddKeypoint"
10078: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10079: stepName = "profile3.Relations2d.AddKeypoint"
10080: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10081: stepName = "profile3.Relations2d.AddFix"
10082: profile3.Relations2d.AddFix(line4)
10083: stepName = "profile3.Relations2d.AddFix"
10084: profile3.Relations2d.AddFix(line6)
10085: stepName = "profile3.Dimensions.Constraint"
10086: profile3.Dimensions.Constraint = False
10087: stepName = "profile3.Dimensions.AddLength"
10088: dimension8 = profile3.Dimensions.AddLength(line4)
10089: stepName = "profile3.Dimensions.AddLength"
10090: dimension9 = profile3.Dimensions.AddLength(line5)
10091: stepName = "profile3.End"
10092: validation10 = profile3.[End](12)
10093: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10094: stepName = "profile3.Visible"
10095: profile3.Visible = False
10096: stepName = "helpers.BodyVolume"
10097: volume11 = BodyVolume(doc)
10098: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10099: array202 = TypedArray("Profile", New Object() {profile3})
10100: model = doc.Models.AddFiniteExtrudedProtrusion(1, array202, PlaneSide(plane1, 2, 2), 0.01)
10101: stepName = "helpers.CheckFeature"
10102: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10103: stepName = "model.ExtrudedProtrusions.Item"
10104: feature12 = model.ExtrudedProtrusions.Item(1)
10105: stepName = "helpers.BasePlane"
10106: plane13 = BasePlane(doc, "XY")
10107: stepName = "doc.ProfileSets.Add"
10108: ps14 = doc.ProfileSets.Add()
10109: stepName = "ps14.Profiles.Add"
10110: profile15 = ps14.Profiles.Add(plane13)
10111: stepName = "profile15.Circles2d.AddByCenterRadius"
10112: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
10113: stepName = "profile15.Relations2d.AddFix"
10114: profile15.Relations2d.AddFix(circle16)
10115: stepName = "profile15.Dimensions.Constraint"
10116: profile15.Dimensions.Constraint = False
10117: stepName = "profile15.Dimensions.AddCircularDiameter"
10118: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
10119: stepName = "profile15.End"
10120: validation18 = profile15.[End](12)
10121: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
10122: stepName = "profile15.Visible"
10123: profile15.Visible = False
10124: stepName = "helpers.BodyVolume"
10125: volume20 = BodyVolume(doc)
10126: stepName = "model.ExtrudedCutouts.AddThroughAll"
10127: feature19 = model.ExtrudedCutouts.AddThroughAll(profile15, 1, PlaneSide(plane13, 2, 2))
10128: stepName = "helpers.CheckFeature"
10129: CheckFeature(doc, feature19, volume20, "change", "model.ExtrudedCutouts.AddThroughAll", False)
            Case "E03a"
10131: stepName = "helpers.BasePlane"
10132: plane1 = BasePlane(doc, "XY")
10133: stepName = "doc.ProfileSets.Add"
10134: ps2 = doc.ProfileSets.Add()
10135: stepName = "ps2.Profiles.Add"
10136: profile3 = ps2.Profiles.Add(plane1)
10137: stepName = "profile3.Lines2d.AddBy2Points"
10138: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10139: stepName = "profile3.Lines2d.AddBy2Points"
10140: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10141: stepName = "profile3.Lines2d.AddBy2Points"
10142: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10143: stepName = "profile3.Lines2d.AddBy2Points"
10144: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10145: stepName = "profile3.Relations2d.AddKeypoint"
10146: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10147: stepName = "profile3.Relations2d.AddKeypoint"
10148: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10149: stepName = "profile3.Relations2d.AddKeypoint"
10150: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10151: stepName = "profile3.Relations2d.AddKeypoint"
10152: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10153: stepName = "profile3.Relations2d.AddFix"
10154: profile3.Relations2d.AddFix(line4)
10155: stepName = "profile3.Relations2d.AddFix"
10156: profile3.Relations2d.AddFix(line6)
10157: stepName = "profile3.Dimensions.Constraint"
10158: profile3.Dimensions.Constraint = False
10159: stepName = "profile3.Dimensions.AddLength"
10160: dimension8 = profile3.Dimensions.AddLength(line4)
10161: stepName = "profile3.Dimensions.AddLength"
10162: dimension9 = profile3.Dimensions.AddLength(line5)
10163: stepName = "profile3.End"
10164: validation10 = profile3.[End](12)
10165: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10166: stepName = "profile3.Visible"
10167: profile3.Visible = False
10168: stepName = "helpers.BodyVolume"
10169: volume11 = BodyVolume(doc)
10170: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10171: array203 = TypedArray("Profile", New Object() {profile3})
10172: model = doc.Models.AddFiniteExtrudedProtrusion(1, array203, PlaneSide(plane1, 2, 2), 0.01)
10173: stepName = "helpers.CheckFeature"
10174: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10175: stepName = "model.ExtrudedProtrusions.Item"
10176: feature12 = model.ExtrudedProtrusions.Item(1)
10177: stepName = "helpers.BasePlane"
10178: plane13 = BasePlane(doc, "YZ")
10179: stepName = "doc.RefPlanes.AddParallelByDistance"
10180: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
10181: stepName = "helpers.BasePlane"
10182: plane15 = BasePlane(doc, "YZ")
10183: stepName = "doc.RefPlanes.AddParallelByDistance"
10184: plane16 = doc.RefPlanes.AddParallelByDistance(plane15, 0.03, PlaneSide(plane15, 0, 2))
10185: stepName = "helpers.SplitBody"
10186: SplitBody(doc, model, plane16)
            Case "E03b"
10188: stepName = "helpers.BasePlane"
10189: plane1 = BasePlane(doc, "XY")
10190: stepName = "doc.ProfileSets.Add"
10191: ps2 = doc.ProfileSets.Add()
10192: stepName = "ps2.Profiles.Add"
10193: profile3 = ps2.Profiles.Add(plane1)
10194: stepName = "profile3.Lines2d.AddBy2Points"
10195: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10196: stepName = "profile3.Lines2d.AddBy2Points"
10197: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10198: stepName = "profile3.Lines2d.AddBy2Points"
10199: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10200: stepName = "profile3.Lines2d.AddBy2Points"
10201: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10202: stepName = "profile3.Relations2d.AddKeypoint"
10203: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10204: stepName = "profile3.Relations2d.AddKeypoint"
10205: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10206: stepName = "profile3.Relations2d.AddKeypoint"
10207: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10208: stepName = "profile3.Relations2d.AddKeypoint"
10209: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10210: stepName = "profile3.Relations2d.AddFix"
10211: profile3.Relations2d.AddFix(line4)
10212: stepName = "profile3.Relations2d.AddFix"
10213: profile3.Relations2d.AddFix(line6)
10214: stepName = "profile3.Dimensions.Constraint"
10215: profile3.Dimensions.Constraint = False
10216: stepName = "profile3.Dimensions.AddLength"
10217: dimension8 = profile3.Dimensions.AddLength(line4)
10218: stepName = "profile3.Dimensions.AddLength"
10219: dimension9 = profile3.Dimensions.AddLength(line5)
10220: stepName = "profile3.End"
10221: validation10 = profile3.[End](12)
10222: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10223: stepName = "profile3.Visible"
10224: profile3.Visible = False
10225: stepName = "helpers.BodyVolume"
10226: volume11 = BodyVolume(doc)
10227: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10228: array204 = TypedArray("Profile", New Object() {profile3})
10229: model = doc.Models.AddFiniteExtrudedProtrusion(1, array204, PlaneSide(plane1, 2, 2), 0.01)
10230: stepName = "helpers.CheckFeature"
10231: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10232: stepName = "model.ExtrudedProtrusions.Item"
10233: feature12 = model.ExtrudedProtrusions.Item(1)
10234: stepName = "helpers.BasePlane"
10235: plane13 = BasePlane(doc, "YZ")
10236: stepName = "doc.RefPlanes.AddParallelByDistance"
10237: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
10238: stepName = "helpers.BodyVolume"
10239: volume15 = BodyVolume(doc)
10240: stepName = "helpers.BasePlane"
10241: plane16 = BasePlane(doc, "YZ")
10242: stepName = "doc.RefPlanes.AddParallelByDistance"
10243: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 0, 2))
10244: stepName = "helpers.TrimBody"
10245: TrimBody(model, plane17, 5)
10246: stepName = "helpers.CheckFeature"
10247: CheckFeature(doc, model, volume15, "change", "trim", True)
            Case "E03c"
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
10286: stepName = "helpers.BodyVolume"
10287: volume11 = BodyVolume(doc)
10288: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10289: array205 = TypedArray("Profile", New Object() {profile3})
10290: model = doc.Models.AddFiniteExtrudedProtrusion(1, array205, PlaneSide(plane1, 2, 2), 0.01)
10291: stepName = "helpers.CheckFeature"
10292: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10293: stepName = "model.ExtrudedProtrusions.Item"
10294: feature12 = model.ExtrudedProtrusions.Item(1)
10295: stepName = "helpers.BasePlane"
10296: plane13 = BasePlane(doc, "YZ")
10297: stepName = "doc.RefPlanes.AddParallelByDistance"
10298: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
10299: stepName = "helpers.BodyVolume"
10300: volume15 = BodyVolume(doc)
10301: stepName = "helpers.BasePlane"
10302: plane16 = BasePlane(doc, "YZ")
10303: stepName = "doc.RefPlanes.AddParallelByDistance"
10304: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 0, 2))
10305: stepName = "helpers.TrimBody"
10306: TrimBody(model, plane17, 4)
10307: stepName = "helpers.CheckFeature"
10308: CheckFeature(doc, model, volume15, "change", "trim", True)
            Case "E03d"
10310: stepName = "helpers.BasePlane"
10311: plane1 = BasePlane(doc, "XY")
10312: stepName = "doc.ProfileSets.Add"
10313: ps2 = doc.ProfileSets.Add()
10314: stepName = "ps2.Profiles.Add"
10315: profile3 = ps2.Profiles.Add(plane1)
10316: stepName = "profile3.Lines2d.AddBy2Points"
10317: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
10318: stepName = "profile3.Lines2d.AddBy2Points"
10319: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
10320: stepName = "profile3.Lines2d.AddBy2Points"
10321: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
10322: stepName = "profile3.Lines2d.AddBy2Points"
10323: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10324: stepName = "profile3.Relations2d.AddKeypoint"
10325: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10326: stepName = "profile3.Relations2d.AddKeypoint"
10327: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10328: stepName = "profile3.Relations2d.AddKeypoint"
10329: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10330: stepName = "profile3.Relations2d.AddKeypoint"
10331: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10332: stepName = "profile3.Relations2d.AddFix"
10333: profile3.Relations2d.AddFix(line4)
10334: stepName = "profile3.Relations2d.AddFix"
10335: profile3.Relations2d.AddFix(line6)
10336: stepName = "profile3.Dimensions.Constraint"
10337: profile3.Dimensions.Constraint = False
10338: stepName = "profile3.Dimensions.AddLength"
10339: dimension8 = profile3.Dimensions.AddLength(line4)
10340: stepName = "profile3.Dimensions.AddLength"
10341: dimension9 = profile3.Dimensions.AddLength(line5)
10342: stepName = "profile3.End"
10343: validation10 = profile3.[End](12)
10344: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10345: stepName = "profile3.Visible"
10346: profile3.Visible = False
10347: stepName = "helpers.BodyVolume"
10348: volume11 = BodyVolume(doc)
10349: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10350: array206 = TypedArray("Profile", New Object() {profile3})
10351: model = doc.Models.AddFiniteExtrudedProtrusion(1, array206, PlaneSide(plane1, 2, 2), 0.01)
10352: stepName = "helpers.CheckFeature"
10353: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10354: stepName = "model.ExtrudedProtrusions.Item"
10355: feature12 = model.ExtrudedProtrusions.Item(1)
10356: stepName = "helpers.BasePlane"
10357: plane13 = BasePlane(doc, "YZ")
10358: stepName = "doc.RefPlanes.AddParallelByDistance"
10359: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
10360: stepName = "helpers.FaceAt"
10361: face15 = FaceAt(model, 0.05, 0.03, 0.01, 0, 0, 1)
10362: stepName = "helpers.BasePlane"
10363: plane16 = BasePlane(doc, "YZ")
10364: stepName = "doc.RefPlanes.AddParallelByDistance"
10365: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 0, 2))
10366: stepName = "helpers.SplitFaceBy"
10367: SplitFaceBy(model, face15, plane17)
            Case "D04a"
10369: stepName = "helpers.BasePlane"
10370: plane1 = BasePlane(doc, "XZ")
10371: stepName = "doc.ProfileSets.Add"
10372: ps2 = doc.ProfileSets.Add()
10373: stepName = "ps2.Profiles.Add"
10374: profile3 = ps2.Profiles.Add(plane1)
10375: stepName = "profile3.Lines2d.AddBy2Points"
10376: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.0, 0.0, 0), Coordinate(profile3, 0.04, 0.0, 0.0, 1))
10377: stepName = "profile3.Dimensions.Constraint"
10378: profile3.Dimensions.Constraint = False
10379: stepName = "profile3.Dimensions.AddLength"
10380: dimension5 = profile3.Dimensions.AddLength(line4)
10381: stepName = "profile3.Lines2d.AddBy2Points"
10382: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.0, 0.0, 0), Coordinate(profile3, 0.04, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.0, 0.005, 0), Coordinate(profile3, 0.04, 0.0, 0.005, 1))
10383: stepName = "profile3.Dimensions.Constraint"
10384: profile3.Dimensions.Constraint = False
10385: stepName = "profile3.Dimensions.AddLength"
10386: dimension7 = profile3.Dimensions.AddLength(line6)
10387: stepName = "profile3.Lines2d.AddBy2Points"
10388: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.0, 0.005, 0), Coordinate(profile3, 0.04, 0.0, 0.005, 1), Coordinate(profile3, 0.005, 0.0, 0.005, 0), Coordinate(profile3, 0.005, 0.0, 0.005, 1))
10389: stepName = "profile3.Dimensions.Constraint"
10390: profile3.Dimensions.Constraint = False
10391: stepName = "profile3.Dimensions.AddLength"
10392: dimension9 = profile3.Dimensions.AddLength(line8)
10393: stepName = "profile3.Lines2d.AddBy2Points"
10394: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.0, 0.005, 0), Coordinate(profile3, 0.005, 0.0, 0.005, 1), Coordinate(profile3, 0.005, 0.0, 0.03, 0), Coordinate(profile3, 0.005, 0.0, 0.03, 1))
10395: stepName = "profile3.Dimensions.Constraint"
10396: profile3.Dimensions.Constraint = False
10397: stepName = "profile3.Dimensions.AddLength"
10398: dimension11 = profile3.Dimensions.AddLength(line10)
10399: stepName = "profile3.Lines2d.AddBy2Points"
10400: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.0, 0.03, 0), Coordinate(profile3, 0.005, 0.0, 0.03, 1), Coordinate(profile3, 0.0, 0.0, 0.03, 0), Coordinate(profile3, 0.0, 0.0, 0.03, 1))
10401: stepName = "profile3.Dimensions.Constraint"
10402: profile3.Dimensions.Constraint = False
10403: stepName = "profile3.Dimensions.AddLength"
10404: dimension13 = profile3.Dimensions.AddLength(line12)
10405: stepName = "profile3.Lines2d.AddBy2Points"
10406: line14 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.03, 0), Coordinate(profile3, 0.0, 0.0, 0.03, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10407: stepName = "profile3.Dimensions.Constraint"
10408: profile3.Dimensions.Constraint = False
10409: stepName = "profile3.Dimensions.AddLength"
10410: dimension15 = profile3.Dimensions.AddLength(line14)
10411: stepName = "profile3.Relations2d.AddKeypoint"
10412: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
10413: stepName = "profile3.Relations2d.AddKeypoint"
10414: profile3.Relations2d.AddKeypoint(line6, 1, line8, 0)
10415: stepName = "profile3.Relations2d.AddKeypoint"
10416: profile3.Relations2d.AddKeypoint(line8, 1, line10, 0)
10417: stepName = "profile3.Relations2d.AddKeypoint"
10418: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
10419: stepName = "profile3.Relations2d.AddKeypoint"
10420: profile3.Relations2d.AddKeypoint(line12, 1, line14, 0)
10421: stepName = "profile3.Relations2d.AddFix"
10422: profile3.Relations2d.AddFix(line4)
10423: stepName = "profile3.End"
10424: validation16 = profile3.[End](12)
10425: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
10426: stepName = "profile3.Visible"
10427: profile3.Visible = False
10428: stepName = "helpers.BodyVolume"
10429: volume17 = BodyVolume(doc)
10430: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10431: array207 = TypedArray("Profile", New Object() {profile3})
10432: model = doc.Models.AddFiniteExtrudedProtrusion(1, array207, PlaneSide(plane1, 1, 2), 0.03)
10433: stepName = "helpers.CheckFeature"
10434: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10435: stepName = "model.ExtrudedProtrusions.Item"
10436: feature18 = model.ExtrudedProtrusions.Item(1)
10437: stepName = "helpers.FaceAt"
10438: face19 = FaceAt(model, 0.025, 0.015, 0.005, 0, 0, 1)
10439: stepName = "doc.RefPlanes.AddParallelByDistance"
10440: plane20 = doc.RefPlanes.AddParallelByDistance(face19, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
10441: stepName = "doc.ProfileSets.Add"
10442: ps21 = doc.ProfileSets.Add()
10443: stepName = "ps21.Profiles.Add"
10444: profile22 = ps21.Profiles.Add(plane20)
10445: stepName = "profile22.Holes2d.Add"
10446: point23 = profile22.Holes2d.Add(Coordinate(profile22, 0.025, 0.015, 0.005, 0), Coordinate(profile22, 0.025, 0.015, 0.005, 1))
10447: stepName = "profile22.End"
10448: validation24 = profile22.[End](1)
10449: If CInt(validation24) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation24))
10450: stepName = "profile22.Visible"
10451: profile22.Visible = False
10452: stepName = "doc.HoleDataCollection.Add"
10453: holedata25 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
10454: stepName = "helpers.BodyVolume"
10455: volume27 = BodyVolume(doc)
10456: stepName = "model.Holes.AddThroughAll"
10457: hole26 = model.Holes.AddThroughAll(profile22, 1, holedata25)
10458: stepName = "helpers.CheckFeature"
10459: CheckFeature(doc, hole26, volume27, "change", "model.Holes.AddThroughAll", False)
            Case "D06a"
10461: stepName = "helpers.BasePlane"
10462: plane1 = BasePlane(doc, "XY")
10463: stepName = "doc.ProfileSets.Add"
10464: ps2 = doc.ProfileSets.Add()
10465: stepName = "ps2.Profiles.Add"
10466: profile3 = ps2.Profiles.Add(plane1)
10467: stepName = "profile3.Lines2d.AddBy2Points"
10468: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
10469: stepName = "profile3.Dimensions.Constraint"
10470: profile3.Dimensions.Constraint = False
10471: stepName = "profile3.Dimensions.AddLength"
10472: dimension5 = profile3.Dimensions.AddLength(line4)
10473: stepName = "profile3.Lines2d.AddBy2Points"
10474: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.02, 0.0, 0), Coordinate(profile3, 0.06, 0.02, 0.0, 1))
10475: stepName = "profile3.Dimensions.Constraint"
10476: profile3.Dimensions.Constraint = False
10477: stepName = "profile3.Dimensions.AddLength"
10478: dimension7 = profile3.Dimensions.AddLength(line6)
10479: stepName = "profile3.Lines2d.AddBy2Points"
10480: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.02, 0.0, 0), Coordinate(profile3, 0.06, 0.02, 0.0, 1), Coordinate(profile3, 0.04, 0.04, 0.0, 0), Coordinate(profile3, 0.04, 0.04, 0.0, 1))
10481: stepName = "profile3.Dimensions.Constraint"
10482: profile3.Dimensions.Constraint = False
10483: stepName = "profile3.Dimensions.AddLength"
10484: dimension9 = profile3.Dimensions.AddLength(line8)
10485: stepName = "profile3.Lines2d.AddBy2Points"
10486: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.04, 0.0, 0), Coordinate(profile3, 0.04, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
10487: stepName = "profile3.Dimensions.Constraint"
10488: profile3.Dimensions.Constraint = False
10489: stepName = "profile3.Dimensions.AddLength"
10490: dimension11 = profile3.Dimensions.AddLength(line10)
10491: stepName = "profile3.Lines2d.AddBy2Points"
10492: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
10493: stepName = "profile3.Dimensions.Constraint"
10494: profile3.Dimensions.Constraint = False
10495: stepName = "profile3.Dimensions.AddLength"
10496: dimension13 = profile3.Dimensions.AddLength(line12)
10497: stepName = "profile3.Relations2d.AddKeypoint"
10498: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
10499: stepName = "profile3.Relations2d.AddKeypoint"
10500: profile3.Relations2d.AddKeypoint(line6, 1, line8, 0)
10501: stepName = "profile3.Relations2d.AddKeypoint"
10502: profile3.Relations2d.AddKeypoint(line8, 1, line10, 0)
10503: stepName = "profile3.Relations2d.AddKeypoint"
10504: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
10505: stepName = "profile3.Relations2d.AddFix"
10506: profile3.Relations2d.AddFix(line4)
10507: stepName = "profile3.End"
10508: validation14 = profile3.[End](12)
10509: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
10510: stepName = "profile3.Visible"
10511: profile3.Visible = False
10512: stepName = "helpers.BodyVolume"
10513: volume15 = BodyVolume(doc)
10514: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10515: array208 = TypedArray("Profile", New Object() {profile3})
10516: model = doc.Models.AddFiniteExtrudedProtrusion(1, array208, PlaneSide(plane1, 2, 2), 0.01)
10517: stepName = "helpers.CheckFeature"
10518: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10519: stepName = "model.ExtrudedProtrusions.Item"
10520: feature16 = model.ExtrudedProtrusions.Item(1)
10521: stepName = "helpers.FaceAt"
10522: face17 = FaceAt(model, 0.02, 0.02, 0.01, 0, 0, 1)
10523: stepName = "doc.RefPlanes.AddParallelByDistance"
10524: plane18 = doc.RefPlanes.AddParallelByDistance(face17, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
10525: stepName = "doc.ProfileSets.Add"
10526: ps19 = doc.ProfileSets.Add()
10527: stepName = "ps19.Profiles.Add"
10528: profile20 = ps19.Profiles.Add(plane18)
10529: stepName = "profile20.Holes2d.Add"
10530: point21 = profile20.Holes2d.Add(Coordinate(profile20, 0.02, 0.02, 0.01, 0), Coordinate(profile20, 0.02, 0.02, 0.01, 1))
10531: stepName = "profile20.End"
10532: validation22 = profile20.[End](1)
10533: If CInt(validation22) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation22))
10534: stepName = "profile20.Visible"
10535: profile20.Visible = False
10536: stepName = "doc.HoleDataCollection.Add"
10537: holedata23 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.01, 0.0, 0.0, 0.0, 0.0, 0)
10538: stepName = "helpers.BodyVolume"
10539: volume25 = BodyVolume(doc)
10540: stepName = "model.Holes.AddThroughAll"
10541: hole24 = model.Holes.AddThroughAll(profile20, 1, holedata23)
10542: stepName = "helpers.CheckFeature"
10543: CheckFeature(doc, hole24, volume25, "change", "model.Holes.AddThroughAll", False)
            Case Else
10545: Throw New Exception("No emitted design: " & id)
        End Select
        Catch ex As Exception
10548: If flangeDiagnosticText <> "" Then LogMessage(id & ": " & flangeDiagnosticText)
10549: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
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
10560: Return ConvertLibrary(DirectCast(library, System.Runtime.InteropServices.ComTypes.ITypeLib))
    End Function
    Public Shared Function ConvertLibrary(ByVal library As System.Runtime.InteropServices.ComTypes.ITypeLib) As System.Reflection.Assembly
10563: Dim name As String = System.Runtime.InteropServices.Marshal.GetTypeLibName(library)
10564: If Cache.ContainsKey(name) Then Return Cache(name)
10565: Dim converter As New System.Runtime.InteropServices.TypeLibConverter()
10566: Dim result As System.Reflection.Assembly = converter.ConvertTypeLibToAssembly(library, "Interop." & name & ".dll", System.Runtime.InteropServices.TypeLibImporterFlags.None, New InteropSink(), Nothing, Nothing, "Interop." & name, Nothing)
        Cache.Add(name, result)
10568: Return result
    End Function
End Class

'@
Add-Type -TypeDefinition $source -Language VisualBasic -ReferencedAssemblies 'System.dll','System.Core.dll','Microsoft.VisualBasic.dll','System.Web.Extensions.dll'
$designs = @'
[{"id":"P01a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P01b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":7200,"bbox":[[-10,-15,0],[10,15,12]]}},{"id":"P02a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":62831.85,"bbox":[[-30,-30,0],[30,30,40]]}},{"id":"P02b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":47123.89,"bbox":[[null,null,0],[null,null,40]],"hints":[{"bbox":[[null,null,-40],[null,null,0]],"text":"It sits below the XY plane (upside down). Fig. 2 shows how to keep it above."}]}},{"id":"P03a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5803.65,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P03b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5671.7,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P04a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5991.42,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P04b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5980.69,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P04c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5982.83,"bbox":[[-10,-15,0],[10,15,10]],"hints":[{"volume":5961.36,"text":"Both edges look like R3, so it was probably made from P04b. Open P04a (R2), add the second edge to the same fillet, and Save As P04c."}]}},{"id":"P04d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":null,"bbox":[[-10,-15,0],[10,15,10]],"manual":"How the radius changes between the two ends is up to the app, so we compare the volume by hand (about 5990.7 mm\u00b3 if the radius grows evenly from R1 at the bottom to R3 at the top)."}},{"id":"P04e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":null,"bbox":[[-10,-15,0],[10,15,10]],"manual":"By symmetry, the evenly varying fillet has the same volume as P04d (about 5990.7 mm\u00b3), so we compare the volume by hand."}},{"id":"P05a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5990,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P05b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5977.5,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P05c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5980,"bbox":[[-10,-15,0],[10,15,10]],"hints":[{"volume":5960,"text":"Both distances look like 2. Distance 1 is 1, Distance 2 is 2."}]}},{"id":"P05d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5980,"bbox":[[-10,-15,0],[10,15,10]],"manual":"Flip swaps the 1 and the 2 between the faces, so its numbers match your P05c on purpose; we check by hand that the 2 is on the other face. P05d must not be the same as P05c.","hints":[{"volume":5960,"text":"Both distances look like 2. Distance 1 is 1, Distance 2 is 2."}]}},{"id":"P05e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5976.91,"bbox":[[-10,-15,0],[10,15,10]],"hints":[{"volume":5930.72,"text":"The cut is 2 \u00d7 3.46, not 2 \u00d7 1.15: the angle looks like 60\u00b0, or it was measured from the other face. Check the Angle is 30; if it is, write on the card that the app measured it from the other face."},{"volume":5960,"text":"Both sides of the cut look like 2: the angle may still be 45\u00b0. Set the Angle to 30."}]}},{"id":"P05f","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5976.91,"bbox":[[-10,-15,0],[10,15,10]],"manual":"Flip moves the 2 to the other face, so its numbers match your P05e on purpose; we check by hand that the 2 runs along the other face. P05f must not be the same as P05e.","hints":[{"volume":5930.72,"text":"The cut is 2 \u00d7 3.46, not 2 \u00d7 1.15: the angle looks like 60\u00b0, or it was measured from the other face. Check the Angle is 30; if it is, write on the card that the app measured it from the other face."},{"volume":5960,"text":"Both sides of the cut look like 2: the angle may still be 45\u00b0. Set the Angle to 30."}]}},{"id":"P06a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":2098.5,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P06b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":2672,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P07a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":11623.01,"bbox":[[0,0,0],[60,40,5]]}},{"id":"P07b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":11497.35,"bbox":[[0,0,0],[60,40,5]]}},{"id":"P08a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":13288.94,"bbox":[[-30,-30,0],[30,30,5]]}},{"id":"P08b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":13006.19,"bbox":[[-30,-30,0],[30,30,5]]}},{"id":"P09a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6250,"bbox":[[-10,-20,0],[10,20,10]]}},{"id":"P09b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6300,"bbox":[[-10,-20,0],[10,20,10]]}},{"id":"P10a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":825.71}},{"id":"P10b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":1290.17}},{"id":"P11a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"bbox":[[-10,-10,0],[10,10,30]]}},{"id":"P11b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"bbox":[[-10,-10,0],[10,10,40]]}},{"id":"P12a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"size":[20,30,10]}},{"id":"P12b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":9375,"size":[25,30,12.5]}},{"id":"P13a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":392.7,"bbox":[[-5,-5,15],[5,5,20]]}},{"id":"P13b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":392.7,"bbox":[[-5,-5,20],[5,5,25]]}},{"id":"P14a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":299.43}},{"id":"P14b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":318.09}},{"id":"P15a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P15b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P16a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":392.7,"size":[5,5,20]}},{"id":"S01a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":12000,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S01b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2.5,"bend_radius":1,"k_factor":0.44},"volume":15000,"bbox":[[0,0,0],[100,60,2.5]]}},{"id":"S02a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32,"bbox":[[0,0,0],[100,null,20]]}},{"id":"S02b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":16428.32,"bbox":[[0,0,0],[100,null,25]]}},{"id":"S02c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"The volume depends on the option you picked; we compare it by hand."}},{"id":"S02d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"The volume depends on the option you picked; we compare it by hand."}},{"id":"S02e","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"The volume depends on the option you picked; we compare it by hand."}},{"id":"S02f","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[100,null,20]],"manual":"A part-width flange adds bend reliefs at its ends; we compare it by hand."}},{"id":"S02g","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[100,null,20]],"manual":"A part-width flange adds bend reliefs at its ends; we compare it by hand."}},{"id":"S02h","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32,"bbox":[[0,0,0],[100,null,20]],"manual":"The relief depth doesn't change this part's shape, so we check the setting in the file by hand."}},{"id":"S02i","scripted":false,"why_not":"Installed ordered Solid Edge 2026 has no bend-transition choice for a flange: probed on a real install (2026-11-22) the members of Flange (50), MultiEdgeFlange (59) and ContourFlange (64), the 26 arguments of MultiEdgeFlanges.Add and Flanges.Add, and the 26 sheet-metal rules of the document; none selects how the bends of a flange meet (the only member with Transition in its name on the sheet-metal document switches the solution manager), and a COM setter probe of a BendTransition member was rejected","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"We check the bend transition by hand."}},{"id":"S03a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03e","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03f","scripted":false,"why_not":"Probed 2026 CE full-width/default round bend relief with the specified circular corner relief leaves this twin identical to S03a (volume, faces, bounds and vertex fingerprint); cannot satisfy differs_from while preserving the requested defaults","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S04a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":16970.8}},{"id":"S04b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":17027.88}},{"id":"S04c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"A double hem has values the recipe leaves as they come; we check it by hand.","differs_from":"a"}},{"id":"S04d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"A teardrop hem has values the recipe leaves as they come; we check it by hand.","differs_from":"a"}},{"id":"S04e","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"A rolled hem has values the recipe leaves as they come; we check it by hand.","differs_from":"a"}},{"id":"S04f","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":16970.8,"manual":"Folding the hem the other way keeps the same size and volume, so we check the direction in the file by hand."}},{"id":"S04g","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"A longer hem has values the recipe leaves as they come; we check it by hand.","differs_from":"a"}},{"id":"S05a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}],"flat":[116.95,76.95]}},{"id":"S06a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32}},{"id":"S06b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32}},{"id":"S06c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32,"manual":"The relief width doesn't change this part's size or volume, so we check the setting in the file by hand."}},{"id":"S06d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32,"manual":"The relief shape doesn't change this part's size or volume, so we check the setting in the file by hand."}},{"id":"S07a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11996.14,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S07b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11989.27,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S07c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11984.55,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S13a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11943.45,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S13b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11830.35,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S13c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11660.71,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S13d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11660.71,"bbox":[[0,0,0],[100,60,2]],"flat":[100,60]}},{"id":"A01a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A01b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A01c","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A01d","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A01e","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A02a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A02b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A03a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A03b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A04a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A04b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A05a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A05b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A06a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A06b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A07a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A07b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A08a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A08b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A09a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A09b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A10a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A10b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"S08a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"manual":"The size depends on which side the thickness went; we compare it by hand."}},{"id":"S08b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"manual":"The size depends on which side the thickness went; we compare it by hand."}},{"id":"S09a","scripted":false,"why_not":"Contour flange on an existing edge: ContourFlanges.Add (22 arguments, the last is the chained edge set) was probed on Solid Edge 2026 with the open profile, the edge and the end-of-edge or finite extent, but the first five arguments are required and the call was not accepted with the values tried (ContourFlanges.Add flags: nine required, then optional; the last probe failed on the relief enum name), so no working call is confirmed; the base contour flange (Models.AddBaseContourFlange) is confirmed and used for S08","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"bbox":[[0,null,0],[100,null,null]],"manual":"The flange shape depends on the edge options; we compare it by hand."}},{"id":"S09b","scripted":false,"why_not":"Contour flange on an existing edge: ContourFlanges.Add (22 arguments, the last is the chained edge set) was probed on Solid Edge 2026 with the open profile, the edge and the end-of-edge or finite extent, but the first five arguments are required and the call was not accepted with the values tried (ContourFlanges.Add flags: nine required, then optional; the last probe failed on the relief enum name), so no working call is confirmed; the base contour flange (Models.AddBaseContourFlange) is confirmed and used for S08","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"bbox":[[0,null,0],[100,null,null]],"manual":"The flange shape depends on the edge options; we compare it by hand."}},{"id":"S10a","scripted":false,"why_not":"Probed on Solid Edge 2026: Bends.Add takes one bend-line profile sketched on a flat face, an angle, a fixed side, a moving side and a direction, and folds that one sheet about the line (a 100 x 60 plate with a line at y 30 folded 90 degrees gave bounds y 28.477 to 60, z 0 to 31.523); Tabs has only AddTab (one more flat face), and no member of Bends, Tabs, Flanges, ContourFlanges or Unbends takes two separate faces and joins them with a bend","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"bbox":[[0,0,0],[100,null,30]],"manual":"The bend depends on its options; we compare it by hand."}},{"id":"S11a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"volume":15390.62,"bbox":[[0,0,0],[100,76.95,2]]}},{"id":"S11b","scripted":false,"why_not":"Refold: Unbends.Add works (S11a measured 15390.619 mm3, flat to y 76.953) but Rebends.Add(pBends) on Solid Edge 2026 rejected the unbend feature, its array, the flange and an array of the flange (invalid cast or no such interface), and accepted one face of the unbend feature without refolding (volume stayed 15390.619 mm3, flat), so no confirmed call refolds the bend","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"volume":15428.32,"bbox":[[0,0,0],[100,null,20]]}},{"id":"S12a","scripted":false,"why_not":"Refold: Unbends.Add works (S11a measured 15390.619 mm3, flat to y 76.953) but Rebends.Add(pBends) on Solid Edge 2026 rejected the unbend feature, its array, the flange and an array of the flange (invalid cast or no such interface), and accepted one face of the unbend feature without refolding (volume stayed 15390.619 mm3, flat), so no confirmed call refolds the bend","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"volume":14780.78,"bbox":[[0,0,0],[100,null,20]]}},{"id":"S14a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{}},{"id":"S15a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{}},{"id":"S15b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{}},{"id":"X01a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":2000,"bbox":[[0,0,0],[50,10,5]]}},{"id":"X01b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":2000,"bbox":[[0,0,0],[50,10,5]]}},{"id":"X01c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":1000,"bbox":[[30,0,0],[50,10,5]]}},{"id":"X02a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5607.3,"bbox":[[-20,-15,0],[20,15,5]],"hints":[{"volume":6000,"text":"The block is solid: the extrude took the disc too. Take only the region between the circle and the rectangle."}]}},{"id":"X02b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":392.7,"bbox":[[-5,-5,0],[5,5,5]]}},{"id":"X02c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-20,-15,0],[20,15,5]]}},{"id":"X03a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":500,"bbox":[[20,10,0],[30,20,5]]}},{"id":"X03b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":3000,"bbox":[[0,0,0],[30,20,5]]}},{"id":"X03c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5500,"bbox":[[0,0,0],[50,30,5]]}},{"id":"X04a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6500,"bbox":[[-10,-15,0],[10,15,15]]}},{"id":"X04b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5700,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"X05a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[0,0,0],[50,20,10]]}},{"id":"X05b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":8000,"bbox":[[0,0,0],[50,20,15]]}},{"id":"X06a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":785.4,"bbox":[[-10,0,0],[10,10,5]]}},{"id":"X06b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":785.4,"bbox":[[-10,0,0],[10,10,5]]}},{"id":"X06c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":1392.7,"bbox":[[-15,-5,0],[15,5,5]]}},{"id":"X07a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"X07b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"X08a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5980.69,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"X08b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5946.35,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"X09a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"bbox":[[null,null,0],[null,null,5]]}},{"id":"X10a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10f","scripted":false,"why_not":"Measured on Solid Edge 2026 (z87): the helix protrusion call (Models.AddFiniteBaseHelix) with a zero height still builds a helix pitch x turns tall, so it makes no flat spiral; with a taper angle or taper by ratio it adds no solid at all; and HelicalCurves.AddSpiralCurve (the flat spiral curve, all three of its methods) fails with an invalid index because a new part has no reference axis to give it (RefAxes.Count is 0)","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10g","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X11a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X11b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X12a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X12b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X12c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X13a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X13b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X14a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X14b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X15a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X15b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"E01a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"E01b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,-5],[10,15,5]]}},{"id":"E01c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":8400,"bbox":[[-10,-15,-4],[10,15,10]]}},{"id":"E01d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":7200,"bbox":[[-10,-15,0],[10,15,12]]}},{"id":"E01e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":9000,"bbox":[[-10,-15,-3],[10,15,12]]}},{"id":"E01f","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5572.76,"bbox":[[-10,-15,0],[10,15,10]],"hints":[{"volume":6447.65,"text":"The taper went outward, so the block widens as it rises. Use \u22125\u00b0 (or flip the taper) so it narrows."}]}},{"id":"E02a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":9015.93,"bbox":[[-10,-15,0],[10,15,15]],"hints":[{"volume":7005.31,"text":"The cylinder joined the block. For a, the operation is New Solid, so it stays a second body."}]}},{"id":"E02b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":7005.31,"bbox":[[-10,-15,0],[10,15,15]]}},{"id":"E02c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":3989.38,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"E02d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":2010.62,"bbox":[[-8,-8,0],[8,8,10]]}},{"id":"E02e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":3989.38,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"E03a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":60000,"bbox":[[0,0,0],[100,60,10]],"hints":[{"volume":18000,"text":"Only the x 0\u202630 side is left. For a, the method is Split Solid, so both bodies stay."},{"volume":42000,"text":"Only the x 30\u2026100 side is left. For a, the method is Split Solid, so both bodies stay."}]}},{"id":"E03b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":18000,"bbox":[[0,0,0],[30,60,10]],"hints":[{"volume":42000,"text":"The wrong side was removed: b keeps x 0\u202630 and removes the +X side."}]}},{"id":"E03c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":42000,"bbox":[[30,0,0],[100,60,10]],"hints":[{"volume":18000,"text":"The wrong side was removed: c keeps x 30\u2026100 and removes the \u2212X side."}]}},{"id":"E03d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":60000,"bbox":[[0,0,0],[100,60,10]],"manual":"Splitting with a surface gives the same bodies as the work plane, so we check the method in the file by hand."}},{"id":"E03e","scripted":false,"why_not":"Built and measured on Solid Edge 2026 (z87): Splits.Add with the extruded surface as tool (its construction body) splits the block into the same two bodies as the plane tool of E03a (volume 60000, bounds 0 to 100, 12 faces, same vertices), so the recipe check that this twin must differ from E03a cannot pass","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":60000,"manual":"Splitting with a surface gives the same two solids as the work plane (the surface is removed afterwards), so it looks the same as E03a and we check the method in the file by hand."}},{"id":"D01a","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D01b","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D01c","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D01d","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D01e","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D01f","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D01g","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D01h","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D02a","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D03a","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D03b","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D03c","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D04a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":9608.63,"bbox":[[0,0,0],[40,30,30]]}},{"id":"D05a","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D06a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":21214.6,"bbox":[[0,0,0],[60,40,10]]}},{"id":"D07a","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D08a","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D08b","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D09a","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D09b","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}}]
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
