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
    Public Const BuilderVersion As String = "2026.11.23.4"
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
            ' Measured on Solid Edge 2026 (z87, 2026-11-23): Configurations.Apply changes the occurrences' display state only when Solid Edge
            ' has a visible window. Hidden (Application.Visible = False) every occurrence stays Visible = True after Apply, so the view
            ' representation cannot be applied and read back; the recipe is then reported as not scripted, never as built.
996: If Not CBool(doc.Application.Visible) Then
997: Dim hidden As New Exception("View representations need a visible Solid Edge window: with Application.Visible = False, Configurations.Apply leaves every occurrence Visible = True (measured on Solid Edge 2026), so the hidden view cannot be applied and read back. Start Solid Edge visibly to build this recipe")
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
1013: If CBool(occurrence.Visible)<>(active="Default") Then Throw New Exception("View representation visibility did not persist")
            Next
        End If
    End Sub

    Private Function MultiFlange(ByVal doc As Object, ByVal model As Object, ByVal payload As String, ByVal thickness As Double, ByVal radius As Double, ByVal neutral As Double) As Object
1019: Dim serializer As New JavaScriptSerializer(),settings As Object=serializer.DeserializeObject(payload)
1020: Dim originalLow(2),originalHigh(2) As Double:model.Body.GetExactRange(originalLow,originalHigh)
1021: If settings.ContainsKey("bend_radius") Then radius=CDbl(settings("bend_radius"))/1000
        For Each selector As Object In settings("edges")
            stepName="multi-edge MultiEdgeFlanges.Add"
1024: Dim geometry As Object=selector("edge"),point As Object=geometry("through")
1025: Dim edge As Object=EdgeAt(model,CDbl(point(0))/1000,CDbl(point(1))/1000,CDbl(point(2))/1000,"XYZ".IndexOf(CStr(geometry("dir"))))
1026: Dim before As Double=BodyVolume(doc),m As Object=System.Reflection.Missing.Value
1027: Dim feature As Object=InvokeMultiEdgeFlange(model.MultiEdgeFlanges,New Object(){1,New Object(){edge},If(CStr(settings("direction"))="+Z",2,1),CDbl(settings("height"))/1000,m,m,ApiConstant("FeaturePropertyConstants","igOutsideDimension"),m,m,m,m,m,m,m,m,CDbl(settings("angle"))*Math.PI/180,134,m,m,m,m,m,m,m,m,m})
            CheckFeature(doc,feature,before,"add","multi flange edge",False)
1029: Dim grownLow(2),grownHigh(2) As Double:model.Body.GetExactRange(grownLow,grownHigh)
1030: Dim z1 As Double=grownLow(2),z2 As Double=grownHigh(2)
1031: If CStr(settings("direction"))="+Z" AndAlso (z2<=originalHigh(2)+0.0000001 OrElse z1<originalLow(2)-0.0000001) Then Throw New Exception("Multi-edge flange direction differs from +Z")
1032: Dim relief As String=If(settings.ContainsKey("bend_relief"),CStr(settings("bend_relief")),"default")
1033: Dim width As Double=-1
1034: If settings.ContainsKey("bend_relief_width") AndAlso Not TypeOf settings("bend_relief_width") Is String Then width=CDbl(settings("bend_relief_width"))/1000
1035: If relief<>"default" OrElse width>=0 Then FlangeRelief(feature,relief,width,-1)
        Next
        stepName="CloseCorners.Add/base thickness edge"
1038: Dim input As Object=EdgeAt(model,originalHigh(0)-radius-thickness,originalHigh(1)-radius-thickness,(originalLow(2)+originalHigh(2))/2,2)
1039: Dim treatment As Integer
        Select Case CStr(settings("corner_relief"))
        Case "round":treatment=5
        Case "square":treatment=8
        Case "tear":treatment=4
        Case Else:Throw New Exception("Unknown corner relief shape")
        End Select
1046: Dim size As Double=CDbl(settings("corner_relief_size"))/1000,gap As Double=CDbl(settings("corner_gap"))/1000
1047: Dim previous As Double=BodyVolume(doc)
1048: Dim corner As Object=ApiType("CloseCorners").GetMethod("Add").Invoke(model.CloseCorners,New Object(){input,1,treatment,size,gap,0.5,0.0,size,Math.PI/4})
1049: If CInt(corner.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Corner relief Status=" & corner.Status)
        CheckFeature(doc,corner,previous,"change","corner relief",False)
1051: If CInt(corner.TreatmentType)<>treatment OrElse Math.Abs(CDbl(corner.CornerGap)-gap)>0.000000001 Then Throw New Exception("Corner relief type/gap differs from recipe")
1052: If treatment=5 AndAlso Math.Abs(CDbl(corner.TreatmentDiameter)-size)>0.000000001 Then Throw New Exception("Corner relief diameter differs from recipe")
1053: If treatment=8 AndAlso Math.Abs(CDbl(corner.SquareSize)-size)>0.000000001 Then Throw New Exception("Square corner relief size differs from recipe")
1054: Return corner
    End Function

    Private Function MakeHem(ByVal doc As Object, ByVal model As Object, ByVal kind As String, ByVal direction As String, ByVal gap As Double, ByVal length As Double, ByVal thickness As Double, ByVal neutral As Double) As Object
        stepName="Hems.Add"
1059: Dim low(2),high(2) As Double:model.Body.GetExactRange(low,high)
1060: Dim y As Double=If(direction="-Y",high(1)-thickness,high(1))
1061: Dim edge As Object=EdgeAt(model,(low(0)+high(0))/2,y,high(2),0)
1062: Dim radius As Double,straight As Double,hemType As Integer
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
1074: Throw New Exception("Unknown hem type " & kind)
        End Select
1076: If radius<=0 OrElse straight<=0 Then Throw New Exception("Invalid hem radius or straight length")
1077: Dim method As System.Reflection.MethodInfo=ApiType("Hems").GetMethod("Add")
1078: Dim args As Object()={edge,hemType,radius,straight,9,11,14,thickness/2,4*thickness,1.5*Math.PI,0.0,thickness,thickness,neutral}
1079: Dim feature As Object=method.Invoke(model.Hems,BindFlangeArguments(method,args))
1080: If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Hem feature Status=" & feature.Status & "; type=" & hemType & ", radius=" & radius & ", straight=" & straight)
1081: Dim afterLow(2),afterHigh(2) As Double:model.Body.GetExactRange(afterLow,afterHigh)
1082: If direction="-Y" AndAlso afterHigh(1)>high(1)+0.0000001 Then Throw New Exception("Hem grew in +Y; expected -Y")
1083: If direction="+Y" AndAlso afterHigh(1)<=high(1)+0.0000001 Then Throw New Exception("Hem did not grow in +Y")
1084: Return feature
    End Function

    Private Function UpperFlangeBounds(ByVal model As Object) As Double()
1088: Dim bodyLow(2),bodyHigh(2) As Double
        model.Body.GetExactRange(bodyLow,bodyHigh)
1090: Dim matches As New List(Of Double())(),faces As Object=model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(faces.Count)
1092: Dim low(2),high(2) As Double
            faces.Item(i).GetRange(low,high)
1094: If Math.Abs(low(1)-bodyHigh(1))<0.0000001 AndAlso Math.Abs(high(1)-bodyHigh(1))<0.0000001 AndAlso high(2)>0.01 AndAlso high(0)-low(0)>0.0000001 Then matches.Add(New Double(){low(0),high(0)})
        Next
1096: If matches.Count<>1 Then Throw New Exception("Partial flange outer face expected one match; measured " & matches.Count)
1097: Return matches(0)
    End Function
    Private Sub PartialFlange(ByVal doc As Object, ByVal model As Object, ByVal firstOffset As Double, ByVal width As Double, ByVal secondOffset As Double)
        stepName="partial flange extent"
        ' The extent was set in the MultiEdgeFlanges.Add call (this edge type has no editable width variables); read it
        ' back from the faces of the body: the flange's outer face must span the requested x range.
1103: Dim low(2),high(2) As Double:model.Body.GetExactRange(low,high)
1104: Dim span As Double=high(0)-low(0)
1105: Dim wantedHigh As Double=If(width>=0,firstOffset+width,span-secondOffset)
1106: Dim actual() As Double=UpperFlangeBounds(model)
1107: If Math.Abs(actual(0)-(low(0)+firstOffset))>0.0000001 OrElse Math.Abs(actual(1)-(low(0)+wantedHigh))>0.0000001 Then Throw New Exception("Partial flange X bounds: measured " & actual(0)*1000 & "," & actual(1)*1000 & "; expected " & (low(0)+firstOffset)*1000 & "," & (low(0)+wantedHigh)*1000 & " mm")
        ' CheckFeature already gated the Status and the volume. Installed 2026 CE sometimes raises E_FAIL when a feature's
        ' Status is read right after the add, so this second read is best effort: the face bounds above are the gate.
1110: Dim healthy As Integer = -1
        For attempt As Integer = 1 To 3
            Try
                healthy = CInt(model.MultiEdgeFlanges.Item(model.MultiEdgeFlanges.Count).Status)
                Exit For
            Catch ex As Exception
                LogMessage("Partial flange Status unreadable (attempt " & CStr(attempt) & "): " & SafeError(ex))
                System.Threading.Thread.Sleep(300)
            End Try
        Next
1120: If healthy <> -1 AndAlso healthy <> CInt(ApiConstant("FeatureStatusConstants","igFeatureOK")) Then Throw New Exception("Partial flange edit left an unhealthy feature")
    End Sub
    Private Sub MakeFlatPattern(ByVal doc As Object, ByVal model As Object)
        stepName="FlatPatternModels.Add"
1124: Dim flat As Object=doc.FlatPatternModels.Add(model)
1125: Dim edge As Object=EdgeAt(model,0.05,0,0,0)
1126: Dim face As Object=FaceAt(model,0.05,0.03,0.002,0,0,1)
1127: Dim method As System.Reflection.MethodInfo=ApiType("FlatPatterns").GetMethod("Add")
        stepName="FlatPatterns.Add"
1129: Dim feature As Object=method.Invoke(flat.FlatPatterns,New Object(){edge,face,edge.StartVertex,0})
1130: If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Flat pattern feature Status=" & feature.Status)
1131: Dim low(2),high(2) As Double
        flat.Body.GetExactRange(low,high)
1133: If (high(0)-low(0))*(high(1)-low(1))*(high(2)-low(2))<=0 Then Throw New Exception("Flat pattern has no solid bounds")
        model.MakeActive()
1135: If Not CBool(model.IsModelActive) Then Throw New Exception("Folded model did not reactivate")
    End Sub

    Private contourNote As String = ""
    Private Function InvokeTyped(ByVal owner As Object, ByVal typeName As String, ByVal member As String, ByVal values As Object()) As Object
1140: Dim method As System.Reflection.MethodInfo = ApiType(typeName).GetMethod(member)
1141: If method Is Nothing Then Throw New Exception("Installed " & typeName & "." & member & " signature missing")
1142: If method.GetParameters().Length <> values.Length Then Throw New Exception(typeName & "." & member & " has " & CStr(method.GetParameters().Length) & " parameters; expected " & CStr(values.Length))
1143: Return method.Invoke(owner, BindFlangeArguments(method, values))
    End Function
    ' Contour flange as the first feature. The L profile is the outer face when the thickness goes to the inside of the
    ' corner and the inner face when it goes to the outside; both cross sections are computed here from the legs, the
    ' bend radius and the thickness, and the measured volume and bounds must equal one of them. Real z87 run
    ' (2026-11-22): thickness inside gave 6171.327 mm3 and bounds x 0..50, z 0..30; outside 6491.327 and z -2..30, x to 52.
    Private Sub CheckContourBase(ByVal doc As Object, ByVal model As Object, ByVal legA As Double, ByVal legB As Double, ByVal width As Double, ByVal thickness As Double, ByVal radius As Double)
        stepName="contour flange geometry"
1151: Dim measured As Double=ExactVolume(model.Body)
1152: Dim bend As Double=(Math.PI/2)*(radius+thickness/2)
1153: Dim inside As Double=width*thickness*((legA-radius-thickness)+(legB-radius-thickness)+bend)
1154: Dim outside As Double=width*thickness*((legA-radius)+(legB-radius)+bend)
1155: Dim low(2),high(2) As Double:model.Body.GetExactRange(low,high)
1156: Dim insideBox As Boolean=Math.Abs(low(2))<0.0000001 AndAlso Math.Abs(high(0)-legA)<0.0000001
1157: Dim outsideBox As Boolean=Math.Abs(low(2)+thickness)<0.0000001 AndAlso Math.Abs(high(0)-legA-thickness)<0.0000001
1158: If insideBox AndAlso Math.Abs(measured-inside)<=inside*0.0001 Then
            contourNote="thickness inside the corner"
        ElseIf outsideBox AndAlso Math.Abs(measured-outside)<=outside*0.0001 Then
            contourNote="thickness outside the corner"
        Else
1163: Throw New Exception("Contour flange volume " & CStr(measured*1000000000.0) & " mm3 matches neither side of the L: inside " & CStr(inside*1000000000.0) & ", outside " & CStr(outside*1000000000.0))
        End If
1165: If Math.Abs(high(1)-low(1)-width)>0.0000001 Then Throw New Exception("Contour flange width " & CStr((high(1)-low(1))*1000) & " mm; expected " & CStr(width*1000))
        LogMessage("Contour flange: " & contourNote)
    End Sub
    ' The flange's bend: the first of its two cylindrical faces (inner and outer). Unbends.Add takes one bend face and
    ' unfolds the whole bend (real run: S11a volume 15390.619, flat y to 76.953).
    Private Function BendFace(ByVal model As Object) As Object
        stepName="bend face lookup"
1172: Dim found As New List(Of Object)()
1173: Dim faces As Object=model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(faces.Count)
1175: Dim face As Object=faces.Item(i)
1176: If IsBendFace(face) Then found.Add(face)
        Next
1178: If found.Count<>2 Then Throw New Exception("Expected the inner and outer bend face of one bend; found " & CStr(found.Count))
1179: Return found(0)
    End Function
    ' The flat face of an unfolded bend zone: a planar face on the top plane (z = thickness) that is narrower than 10 mm along y.
    ' Rebends.Add takes this one face and folds the whole bend back (real run on Solid Edge 2026).
    Private Function FlatBendFace(ByVal model As Object, ByVal thickness As Double) As Object
        stepName="flat bend face lookup"
1185: Dim found As New List(Of Object)()
1186: Dim faces As Object=model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(faces.Count)
1188: Dim face As Object=faces.Item(i)
1189: Dim low(2),high(2) As Double
1190: face.GetRange(low,high)
1191: If high(2)-low(2)<0.0000001 AndAlso Math.Abs(low(2)-thickness)<0.0000001 AndAlso high(1)-low(1)>0.0001 AndAlso high(1)-low(1)<0.01 Then found.Add(face)
        Next
1193: If found.Count=0 Then Throw New Exception("No flat bend face on the unfolded sheet")
1194: Return found(0)
    End Function
    Private Function IsBendFace(ByVal face As Object) As Boolean
1197: Dim low(2),high(2) As Double
1198: face.GetRange(low,high)
1199: Dim spans As Integer=0
        For k As Integer=0 To 2
1201: If high(k)-low(k)>0.0000001 Then spans+=1
        Next
        ' a planar face of this part is flat in one axis; a bend face is curved in two
1204: Dim a1 As Double=high(1)-low(1),a2 As Double=high(2)-low(2),a0 As Double=high(0)-low(0)
1205: Return spans=3 OrElse (spans=2 AndAlso a0>0.0000001 AndAlso a1>0.0000001 AndAlso a2>0.0000001)
    End Function

    Private Function ParametricPlate(ByVal doc As Object, ByVal name As String, ByVal width As Double, ByVal height As Double, ByVal distance As Double, ByVal expression As String) As Object
        stepName="Variables.Add/plate_w"
1210: Dim variable As Object=doc.Variables.Add(name,width.ToString("R",Globalization.CultureInfo.InvariantCulture) & " mm",1)
1211: Dim profile As Object=doc.ProfileSets.Add().Profiles.Add(BasePlane(doc,"XY"))
1212: Dim points As Double(,)={{-width/2000,-height/2000},{width/2000,-height/2000},{width/2000,height/2000},{-width/2000,height/2000}}
1213: Dim lines(3) As Object
        For i As Integer=0 To 3
1215: Dim j As Integer=(i+1) Mod 4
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
1227: Dim dimension As Object=profile.Dimensions.AddLength(lines(0))
        dimension.Value=width/1000
        dimension.Formula=name
1230: If CInt(profile.End(1))<>0 Then Throw New Exception("Parametric rectangle invalid")
1231: Dim profiles As Array=TypedArray("Profile",New Object(){profile})
1232: Dim model As Object=doc.Models.AddFiniteExtrudedProtrusion(1,profiles,PlaneSide(profile.Plane,2,2),distance/1000)
        stepName="depth variable query"
1234: Dim variables As Object=doc.Variables.Query("*")
1235: Dim bound As Integer=0
        For i As Integer=1 To CInt(variables.Count)
1237: Dim candidate As Object=variables.Item(i)
            Try
1239: Dim variableName As String=CStr(doc.Variables.GetName(candidate))
1240: If variableName<>name AndAlso Math.Abs(CDbl(candidate.Value)-distance/1000)<0.000000001 Then
1241: candidate.Formula=expression
1242: If CStr(candidate.Formula).Replace(" ","").ToLowerInvariant()<>expression.Replace(" ","").ToLowerInvariant() Then Throw New Exception("Depth formula did not persist")
                    bound+=1
                End If
            Catch ex As System.MissingMemberException
                ' Query can include non-numeric table rows; those cannot be depth dimensions.
            End Try
        Next
1249: If bound<>1 Then Throw New Exception("Depth expression expected one dimension; bound " & bound)
1250: If Math.Abs(CDbl(variable.Value)-width/1000)>0.000000001 OrElse CStr(dimension.Formula).ToLowerInvariant()<>name.ToLowerInvariant() Then Throw New Exception("Native width parameter binding differs from recipe")
1251: Return model
    End Function

    Private Sub FlangeRelief(ByVal feature As Object, ByVal relief As String, ByVal width As Double, ByVal depth As Double)
1255: If relief<>"default" Then
1256: Dim value As Integer=ApiConstant("FlangeFeatureConstants",If(relief="round","seFlangeBendReliefRound","seFlangeBendReliefSquare"))
            stepName="FlangeRelief/Type"
            feature.BendReliefType=value
1259: If CInt(feature.BendReliefType)<>value Then Throw New Exception("Flange relief type did not persist")
        End If
1261: If width>=0 Then
            stepName="FlangeRelief/UseGlobalWidth"
            feature.UseGlobalBendReliefWidth=False
            stepName="FlangeRelief/Width"
            feature.BendReliefWidth=width
1266: If Math.Abs(CDbl(feature.BendReliefWidth)-width)>0.00000001 Then Throw New Exception("Flange relief width did not persist")
        End If
1268: If depth>=0 Then
            feature.UseGlobalBendReliefDepth=False
            stepName="FlangeRelief/Depth"
            feature.BendReliefDepth=depth
1272: If Math.Abs(CDbl(feature.BendReliefDepth)-depth)>0.00000001 Then Throw New Exception("Flange relief depth did not persist")
        End If
1274: If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Flange relief edit left unhealthy feature Status=" & feature.Status)
    End Sub

    Private Sub ApplyAppearance(ByVal doc As Object, ByVal target As Object, ByVal color As String, ByVal kind As String)
        stepName="FaceStyles.Add"
1279: Dim parent As String = ""
1280: Dim style As Object=Nothing
        Try
            style=doc.FaceStyles.Item("FixtureBuilderSE_" & color)
        Catch ex As Exception
            style=doc.FaceStyles.Add("FixtureBuilderSE_" & color,parent)
        End Try
1286: Dim red As Single = If(color = "red", CSng(1), CSng(0)), blue As Single = If(color = "blue", CSng(1), CSng(0))
1287: Dim green As Single = If(color = "green", CSng(1), CSng(0))
        stepName="FaceStyle.SetDiffuse"
        style.SetDiffuse(red, green, blue)
        stepName="ApplyAppearance/" & kind
1291: If kind = "model" Then
            ApiType("Body").GetProperty("Style").SetValue(target.Body, style, Nothing)
        ElseIf kind = "occurrence" Then
            ApiType("Occurrence").GetProperty("FaceStyle").SetValue(target, style, Nothing)
        Else
            ApiType("Face").GetProperty("Style").SetValue(target, style, Nothing)
        End If
1298: Dim assigned As Object
1299: If kind="model" Then
            assigned=ApiType("Body").GetProperty("Style").GetValue(target.Body,Nothing)
        ElseIf kind="occurrence" Then
            assigned=ApiType("Occurrence").GetProperty("FaceStyle").GetValue(target,Nothing)
        Else
            assigned=ApiType("Face").GetProperty("Style").GetValue(target,Nothing)
        End If
1306: Dim r, g, b As Single
        assigned.GetDiffuse(r,g,b)
1308: If Math.Abs(r-red) > 0.00001 OrElse Math.Abs(g-green) > 0.00001 OrElse Math.Abs(b-blue) > 0.00001 Then Throw New Exception("Appearance did not retain requested RGB")
    End Sub

    Private Function Dependency(ByVal id As String) As String
        Try
1313: Dim filename As String = Path.Combine(RunFolder, id & ".par")
1314: If Not File.Exists(filename) Then Throw New Exception("Missing successful native dependency " & id)
1315: Return filename
        Catch ex As Exception
1317: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Sub ClearInitialRelations(ByVal occurrence As Object)
        Try
        ' Newly inserted occurrence has no user relations; remove automatic ground.
        For i As Integer = occurrence.Relations3d.Count To 1 Step -1
1325: occurrence.Relations3d.Item(i).Delete()
        Next
        Catch ex As Exception
1328: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Function SafeError(ByVal ex As Exception) As String
        While ex.InnerException IsNot Nothing
            ex = ex.InnerException
        End While
1336: Dim message As String = ex.Message
        message = System.Text.RegularExpressions.Regex.Replace(message, "(?i)[A-Z]:\\[^\r\n""<>|]*|\\\\[^\r\n""<>|]+", "<path>")
        message = System.Text.RegularExpressions.Regex.Replace(message, "/(?:[^\s/]+/)+[^\s]*", "<path>")
        For Each value As String In New String() {Environment.UserName, Environment.MachineName}
1340: If value.Length > 0 Then message = System.Text.RegularExpressions.Regex.Replace(message, "(?i)\b" & System.Text.RegularExpressions.Regex.Escape(value) & "\b", "<private>")
        Next
1342: Return message
    End Function

    Private Sub BlankProperties(ByVal doc As Object)
1346: Dim sets As Object = doc.Properties
1347: Dim summary As Object = doc.SummaryInfo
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
1362: If prop Is Nothing Then Continue For
                Try
1364: Dim key As String = CStr(prop.Name).Replace(" ", "").Replace("-", "").ToLowerInvariant()
1365: If New List(Of String)(New String() {"author", "company", "lastauthor", "lastsavedby", "manager", "username", "hardware"}).Contains(key) Then prop.Value = ""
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
1377: Dim low() As Double = {Double.PositiveInfinity, Double.PositiveInfinity, Double.PositiveInfinity}
1378: Dim high() As Double = {Double.NegativeInfinity, Double.NegativeInfinity, Double.NegativeInfinity}
1379: Dim volume As Double = 0, bodies As Integer = 0, faces As Integer = 0, edges As Integer = 0
1380: Dim vertices As New SortedSet(Of String)()
1381: Dim readable As New List(Of Object)()
        For i As Integer = 1 To CInt(doc.Models.Count)
            Try
1384: Dim candidate As Object = doc.Models.Item(i).Body
1385: Dim probe(2), probe2(2) As Double
1386: candidate.GetExactRange(probe, probe2)
                readable.Add(candidate)
            Catch readFailure As System.Runtime.InteropServices.COMException
                LogMessage("model " & CStr(i) & " has no readable body; skipped in the measurement")
            End Try
        Next
        For Each body As Object In readable
1393: Dim a(2), b(2) As Double
            body.GetExactRange(a, b)
            ' Measured on z87: with several bodies the exact physical-properties call reports the whole part for each body,
            ' so each body is read with its own Body.Volume (exact for planar and cylindrical solids) instead.
            volume += If(readable.Count > 1, CDbl(body.Volume), ExactVolume(body)) * 1000000000.0
            bodies += 1
            faces += CInt(body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll")).Count)
            edges += CInt(body.Edges(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll")).Count)
            For j As Integer=1 To CInt(body.Vertices.Count)
1402: Dim point(2) As Double
                body.Vertices.Item(j).GetPointData(point)
                vertices.Add(String.Join(",",Array.ConvertAll(point,Function(v) Math.Round(v*1000,6).ToString("F6",Globalization.CultureInfo.InvariantCulture))))
            Next
            For k As Integer = 0 To 2
                low(k) = Math.Min(low(k), a(k) * 1000.0)
                high(k) = Math.Max(high(k), b(k) * 1000.0)
            Next
        Next
1411: If bodies = 0 OrElse Double.IsNaN(volume) OrElse Double.IsInfinity(volume) OrElse volume <= 0 Then Throw New Exception("Invalid measured solid volume")
        For k As Integer = 0 To 2
1413: If Double.IsNaN(low(k)) OrElse Double.IsInfinity(low(k)) OrElse Double.IsNaN(high(k)) OrElse Double.IsInfinity(high(k)) OrElse low(k) > high(k) Then Throw New Exception("Invalid measured bounds")
        Next
1415: Dim fingerprint As String
        Using hash As System.Security.Cryptography.SHA256=System.Security.Cryptography.SHA256.Create()
            fingerprint=Convert.ToBase64String(hash.ComputeHash(System.Text.Encoding.UTF8.GetBytes(String.Join(";",vertices))))
        End Using
1419: Return New Dictionary(Of String, Object) From {{"vertex_fingerprint",fingerprint},{"volume", volume}, {"bbox", New Object() {low, high}}, {"size", New Double() {high(0)-low(0), high(1)-low(1), high(2)-low(2)}}, {"bodies", bodies}, {"faces", faces}, {"edges", edges}}
    End Function
    Private acceptedMeasurements As New Dictionary(Of String,Dictionary(Of String,Object))()
    Private Sub MeasureSheet(ByVal doc As Object, ByVal measured As Dictionary(Of String,Object))
1423: Dim settings As New Dictionary(Of String,Object)()
        For Each entry As String() In New String()(){New String(){"thickness","seSheetMetalGlobalMaterialThickness"},New String(){"bend_radius","seSheetMetalGlobalBendRadius"},New String(){"k_factor","seSheetMetalGlobalNeutralFactor"}}
1425: Dim value As Object=Nothing
            doc.GetGlobalParameter(ApiConstant("SheetMetalGlobalConstants",entry(1)),value)
            settings(entry(0))=CDbl(value)*If(entry(0)="k_factor",1,1000)
        Next
        measured("solidworks_sheet")=settings
1430: If CInt(doc.FlatPatternModels.Count)>0 Then
1431: Dim low(2),high(2) As Double
            doc.FlatPatternModels.Item(1).Body.GetExactRange(low,high)
1433: Dim sizes() As Double={(high(0)-low(0))*1000,(high(1)-low(1))*1000,(high(2)-low(2))*1000}
            Array.Sort(sizes)
            measured("flat")=New Double(){sizes(2),sizes(1)}
        End If
    End Sub
    Private Sub CompareTwin(ByVal id As String, ByVal measured As Dictionary(Of String,Object), ByVal expected As Object, ByVal misses As List(Of String))
1439: Dim baseId As String=Nothing
1440: If expected.ContainsKey("differs_from") Then baseId=id.Substring(0,id.Length-1) & CStr(expected("differs_from"))
1441: If expected.ContainsKey("manual") AndAlso (id="P05d" OrElse id="P05f") Then baseId=If(id="P05d","P05c","P05e")
1442: If baseId Is Nothing Then Return
1443: If Not acceptedMeasurements.ContainsKey(baseId) Then
            misses.Add("differs_from: measured missing successful " & baseId & ", expected own base measurement")
            Return
        End If
1447: Dim previous As Dictionary(Of String,Object)=acceptedMeasurements(baseId)
1448: Dim same As Boolean=CDbl(previous("faces"))=CDbl(measured("faces")) AndAlso Math.Abs(CDbl(previous("volume"))-CDbl(measured("volume")))<=Math.Abs(CDbl(previous("volume")))*VolumeTolerance
        For i As Integer=0 To 1
            For k As Integer=0 To 2
1451: If Math.Abs(CDbl(previous("bbox")(i)(k))-CDbl(measured("bbox")(i)(k)))>LengthTolerance Then same=False
            Next
        Next
1454: If CStr(previous("vertex_fingerprint"))<>CStr(measured("vertex_fingerprint")) Then same=False
1455: If same Then misses.Add("differs_from " & baseId & ": measured identical volume=" & measured("volume") & ", faces=" & measured("faces") & " and bounds/vertices; expected changed geometry")
    End Sub

    Private Sub CompareNumber(ByVal misses As List(Of String), ByVal label As String, ByVal actual As Object, ByVal expected As Object, ByVal tolerance As Double)
1459: If expected Is Nothing Then Return
1460: Dim a As Double = CDbl(actual), b As Double = CDbl(expected)
1461: If Double.IsNaN(a) OrElse Double.IsInfinity(a) OrElse Math.Abs(a-b) > tolerance Then misses.Add(label & ": measured " & a.ToString("R", Globalization.CultureInfo.InvariantCulture) & ", expected " & b.ToString("R", Globalization.CultureInfo.InvariantCulture))
    End Sub
    Private Function ImportTemplate(ByVal pattern As String) As String
        ' STEP import needs a template; any installed metric template of the right kind works, ANSI Metric preferred.
1465: Dim root As String = Path.Combine(Path.GetDirectoryName(programFolder), "Template")
1466: If Not Directory.Exists(root) Then Return Nothing
1467: Dim found As New List(Of String)(Directory.GetFiles(root, pattern, SearchOption.AllDirectories))
        found.Sort(StringComparer.OrdinalIgnoreCase)
        For Each candidate As String In found
1470: If candidate.IndexOf("ANSI Metric", StringComparison.OrdinalIgnoreCase) >= 0 Then Return candidate
        Next
1472: Return If(found.Count > 0, found(0), Nothing)
    End Function
    Private Function BytesContain(ByVal data As Byte(), ByVal needle As Byte()) As Boolean
        For i As Integer = 0 To data.Length - needle.Length
1476: If data(i) = needle(0) Then
1477: Dim j As Integer = 1
                While j < needle.Length AndAlso data(i + j) = needle(j)
                    j += 1
                End While
1481: If j = needle.Length Then Return True
            End If
        Next
1484: Return False
    End Function
    Private Sub Readback(ByVal app As Object, ByVal id As String, ByVal nativeSuffix As String, ByVal row As Dictionary(Of String, Object))
        ' Reopen what was just saved (native, then the STEP translated back in) and compare with the pre-save measurement.
1488: Dim measured As Dictionary(Of String, Object) = CType(row("measured"), Dictionary(Of String, Object))
1489: Dim report As New Dictionary(Of String, Object)()
        For Each suffix As String In New String() {nativeSuffix, ".step"}
1491: Dim doc As Object = Nothing
1492: Dim misses As New List(Of String)()
1493: Dim kind As String = If(suffix = ".step", "STEP", "native")
            Try
1495: stepName = "readback/open " & kind
1496: Dim target As String = Path.Combine(RunFolder, id & suffix)
1497: If suffix <> ".step" AndAlso nativeSuffix <> ".asm" Then
                    ' A saved part or sheet metal file always carries its solid in the PARASOLID storage (stream STREAM0.P_B, stored as UTF-16 names in the
                    ' directory). A file without it opens as an empty part (a loft once saved that way), so it never counts as built.
1500: If Not BytesContain(File.ReadAllBytes(target), System.Text.Encoding.Unicode.GetBytes("STREAM0.P_B")) Then Throw New Exception(id & " saved native file has no solid body stream (PARASOLID/STREAM0.P_B)")
                End If
1502: If suffix = ".step" Then
1503: Dim template As String = ImportTemplate(If(nativeSuffix = ".asm", "*metric assembly.asm", "*metric part.par"))
1504: If template Is Nothing Then
                        report(kind) = "skipped: no installed metric template for STEP import"
                        Continue For
                    End If
1508: doc = app.Documents.OpenWithTemplate(target, template, False)
                Else
1510: doc = app.Documents.Open(target)
                End If
1512: stepName = "readback/measure " & kind
1513: If nativeSuffix = ".asm" Then
                    ' A suppressed or excluded occurrence is not counted by the live session but is stored in the file, so a
                    ' reopened assembly may hold more occurrences, never fewer.
1516: If CInt(doc.Occurrences.Count) < CInt(measured("components")) Then misses.Add(id & " " & kind & " components: measured " & CStr(doc.Occurrences.Count) & ", expected at least " & CStr(measured("components")))
1517: If suffix <> ".step" Then CompareNumber(misses, id & " native relationships", doc.Relations3d.Count, measured("relationships"), 0)
                    report(kind) = New Dictionary(Of String, Object) From {{"components", CInt(doc.Occurrences.Count)}}
                Else
1520: Dim got As Dictionary(Of String, Object) = MeasurePart(doc)
1521: If suffix = ".step" AndAlso CInt(measured("bodies")) > 1 Then
                        ' Measured on z87: a STEP of two bodies comes back as one body (overlapping bodies joined into their union,
                        ' split bodies as the first one), so the STEP of a several-body part is only required to re-open as a
                        ' solid no bigger than the part; the native file carries the full comparison.
1525: If CDbl(got("volume")) <= 0 OrElse CDbl(got("volume")) > CDbl(measured("volume")) * 1.0001 Then misses.Add(id & " STEP volume: measured " & CStr(got("volume")) & ", expected a solid of at most " & CStr(measured("volume")))
                        report(kind) = New Dictionary(Of String, Object) From {{"volume", got("volume")}, {"bbox", got("bbox")}, {"faces", got("faces")}, {"note", "several-body part: the STEP re-enters as one body, so only a size bound is checked"}}
                        Continue For
                    End If
                    CompareNumber(misses, id & " " & kind & " volume", got("volume"), measured("volume"), Math.Abs(CDbl(measured("volume"))) * 0.0001)
1530: Dim lowGot As Double() = DirectCast(DirectCast(got("bbox"), Object())(0), Double()), highGot As Double() = DirectCast(DirectCast(got("bbox"), Object())(1), Double())
1531: Dim lowWant As Double() = DirectCast(DirectCast(measured("bbox"), Object())(0), Double()), highWant As Double() = DirectCast(DirectCast(measured("bbox"), Object())(1), Double())
                    For k As Integer = 0 To 2
                        CompareNumber(misses, id & " " & kind & " bbox low[" & CStr(k) & "]", lowGot(k), lowWant(k), 0.01)
                        CompareNumber(misses, id & " " & kind & " bbox high[" & CStr(k) & "]", highGot(k), highWant(k), 0.01)
                    Next
1536: If suffix <> ".step" Then CompareNumber(misses, id & " native faces", got("faces"), measured("faces"), 0)
                    report(kind) = New Dictionary(Of String, Object) From {{"volume", got("volume")}, {"bbox", got("bbox")}, {"faces", got("faces")}}
                End If
            Finally
1540: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
            End Try
1542: If misses.Count > 0 Then Throw New Exception("saved " & kind & " readback differs: " & String.Join("; ", misses.ToArray()))
        Next
        row("readback") = report
    End Sub
    Private Function CompareExpected(ByVal measured As Dictionary(Of String, Object), ByVal expected As Object) As List(Of String)
1547: Dim misses As New List(Of String)()
1548: If expected.ContainsKey("volume") AndAlso expected("volume") IsNot Nothing Then CompareNumber(misses, "volume", measured("volume"), expected("volume"), Math.Abs(CDbl(expected("volume"))) * VolumeTolerance)
1549: If expected.ContainsKey("bbox") AndAlso expected("bbox") IsNot Nothing Then
            For i As Integer = 0 To 1
                For k As Integer = 0 To 2
                    CompareNumber(misses, "bbox[" & i & "][" & k & "]", measured("bbox")(i)(k), expected("bbox")(i)(k), LengthTolerance)
                Next
            Next
        End If
1556: If expected.ContainsKey("size") AndAlso expected("size") IsNot Nothing Then
            For k As Integer = 0 To 2
                CompareNumber(misses, "size[" & k & "]", measured("size")(k), expected("size")(k), LengthTolerance)
            Next
        End If
        For Each key As String In New String() {"bodies", "faces", "edges"}
1562: If expected.ContainsKey(key) Then CompareNumber(misses, key, measured(key), expected(key), 0)
        Next
1564: If expected.ContainsKey("solidworks_sheet") Then
1565: If Not measured.ContainsKey("solidworks_sheet") Then
                misses.Add("sheet settings: measured missing, expected native sheet settings")
            Else
                For Each key As String In New String(){"thickness","bend_radius","k_factor"}
1569: If expected("solidworks_sheet").ContainsKey(key) Then CompareNumber(misses,"sheet." & key,measured("solidworks_sheet")(key),expected("solidworks_sheet")(key),If(key="k_factor",0.00000001,LengthTolerance))
                Next
            End If
        End If
1573: If expected.ContainsKey("flat") AndAlso expected("flat") IsNot Nothing Then
1574: If Not measured.ContainsKey("flat") Then
                misses.Add("flat: measured missing, expected flat dimensions")
            Else
                For k As Integer=0 To 1
                    CompareNumber(misses,"flat[" & k & "]",measured("flat")(k),expected("flat")(k),LengthTolerance)
                Next
            End If
        End If
1582: Return misses
    End Function

    ' ---- Drawings (Draft documents). Everything below is read by the emitter from solidedge_draft.vb. Lengths are metres in the API.
    Private draftDims As New List(Of Object)()

    Private Function DNum(ByVal v As Object) As Double
1589: Return Convert.ToDouble(v, Globalization.CultureInfo.InvariantCulture)
    End Function
    Private Function DDict(ByVal v As Object) As Dictionary(Of String, Object)
1592: Return CType(v, Dictionary(Of String, Object))
    End Function
    Private Function DList(ByVal v As Object) As Object()
1595: If v Is Nothing Then Return New Object() {}
1596: Return CType(v, Object())
    End Function
    Private Function DHas(ByVal d As Dictionary(Of String, Object), ByVal key As String) As Boolean
1599: Return d.ContainsKey(key) AndAlso d(key) IsNot Nothing
    End Function
    Private Function DScale(ByVal text As Object) As Double
1602: If text Is Nothing Then Return 1.0
1603: Dim p As String() = CStr(text).Split(":"c)
1604: Return DNum(p(0)) / DNum(p(1))
    End Function
    Private Function DSheetCode(ByVal size As String, ByVal orientation As String) As Integer
1607: Dim tall As Boolean = orientation.StartsWith("portrait")
1608: If size = "A4" Then Return If(tall, 28, 29)
1609: If size = "A3" Then Return If(tall, 30, 31)
1610: If size = "Letter" Then Return If(tall, 12, 13)
1611: Throw New Exception("Sheet size " & size & " is not mapped")
    End Function
    Private Function DTemplate() As String
1614: Dim p As String = Path.Combine(Path.GetDirectoryName(programFolder), "Template", "ISO Metric", "iso metric draft.dft")
1615: If Not File.Exists(p) Then Throw New Exception("The installed Solid Edge has no ISO Metric draft template")
1616: Return p
    End Function
    Private Sub DBuildPart(ByVal app As Object, ByVal partId As String)
1619: Dim target As String = Path.Combine(RunFolder, partId & ".par")
1620: If File.Exists(target) Then Return
1621: Dim doc As Object = Nothing
        Try
1623: stepName = "draft model " & partId
            currentRecipe = partId
1625: doc = app.Documents.Add("SolidEdge.PartDocument")
1626: doc.ModelingMode = 2
            InitializeInterop(app)
1628: BuildDesign(doc, partId)
1629: BlankProperties(doc)
1630: doc.SaveAs(target)
        Finally
            currentRecipe = ""
1633: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
        End Try
    End Sub
    Private Sub DBuildModel(ByVal app As Object, ByVal model As Dictionary(Of String, Object))
        For Each part As Object In DList(model("parts"))
            DBuildPart(app, CStr(DDict(part)("id")))
        Next
1640: If CStr(model("kind")) <> "assembly" Then Return
1641: Dim target As String = Path.Combine(RunFolder, CStr(model("file")))
1642: If File.Exists(target) Then Return
1643: Dim doc As Object = Nothing
        Try
1645: stepName = "draft assembly " & CStr(model("name"))
1646: doc = app.Documents.Add("SolidEdge.AssemblyDocument")
1647: BlankProperties(doc)
1648: doc.SaveAs(target)
            For Each c As Object In DList(model("components"))
1650: Dim comp As Dictionary(Of String, Object) = DDict(c)
1651: Dim occ As Object = doc.Occurrences.AddByFilename(Dependency(Path.GetFileNameWithoutExtension(CStr(comp("file")))))
                ClearInitialRelations(occ)
1653: Dim at As Object() = DList(comp("at"))
                occ.PutTransform(DNum(at(0)) / 1000, DNum(at(1)) / 1000, DNum(at(2)) / 1000, 0, 0, 0)
1655: If CBool(comp("grounded")) Then doc.Relations3d.AddGround(occ)
            Next
1657: BlankProperties(doc)
1658: doc.SaveAs(target)
        Finally
1660: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
        End Try
    End Sub
    Private Function DLines(ByVal view As Object) As List(Of Double())
        ' straight edges of a view: x1,y1,x2,y2 in metres in the view's own sheet frame
1665: Dim result As New List(Of Double())()
1666: Dim lines As Object = view.DVLines2d
        For i As Integer = 1 To CInt(lines.Count)
1668: Dim x1, y1, x2, y2 As Double
            lines.Item(i).GetStartPoint(x1, y1)
            lines.Item(i).GetEndPoint(x2, y2)
            result.Add(New Double() {x1, y1, x2, y2})
        Next
1673: Return result
    End Function
    Private Function DLineIndex(ByVal view As Object, ByVal horizontal As Boolean, ByVal length As Double, ByVal pick As String) As Integer
        ' index (1 based) of the horizontal or vertical edge of the wanted length; pick = min/max of the cross coordinate
1677: Dim best As Integer = 0, bestCross As Double = 0
1678: Dim all As List(Of Double()) = DLines(view)
        For i As Integer = 0 To all.Count - 1
1680: Dim l As Double() = all(i)
1681: Dim len As Double = Math.Sqrt((l(2) - l(0)) ^ 2 + (l(3) - l(1)) ^ 2)
1682: Dim isH As Boolean = Math.Abs(l(3) - l(1)) < 0.0000001
1683: Dim isV As Boolean = Math.Abs(l(2) - l(0)) < 0.0000001
1684: If Math.Abs(len - length) > 0.00001 Then Continue For
1685: If horizontal AndAlso Not isH Then Continue For
1686: If Not horizontal AndAlso Not isV Then Continue For
1687: Dim cross As Double = If(horizontal, l(1), l(0))
1688: If best = 0 OrElse (pick = "min" AndAlso cross < bestCross) OrElse (pick = "max" AndAlso cross > bestCross) Then
                best = i + 1
                bestCross = cross
            End If
        Next
1693: If best = 0 Then Throw New Exception("no " & If(horizontal, "horizontal", "vertical") & " edge of length " & CStr(Math.Round(length * 1000, 3)) & " mm in the view")
1694: Return best
    End Function
    Private Function DDump(ByVal view As Object) As String
1697: Dim parts As New List(Of String)()
        For Each l As Double() In DLines(view)
            parts.Add("(" & CStr(Math.Round(l(0) * 1000, 2)) & "," & CStr(Math.Round(l(1) * 1000, 2)) & ")-(" & CStr(Math.Round(l(2) * 1000, 2)) & "," & CStr(Math.Round(l(3) * 1000, 2)) & ")")
        Next
1701: Dim circles As Object = view.DVCircles2d
        For i As Integer = 1 To CInt(circles.Count)
1703: Dim cx, cy As Double
            circles.Item(i).GetCenterPoint(cx, cy)
            parts.Add("circle@" & CStr(Math.Round(cx * 1000, 2)) & "," & CStr(Math.Round(cy * 1000, 2)))
        Next
1707: Return String.Join(" ", parts.ToArray())
    End Function
    Private Function DDimValue(ByVal d As Object) As Double
1710: Return CDbl(d.Value)
    End Function
    Private Sub DMakeHoleCenterline(ByVal sh As Object, ByVal view As Object)
        ' The centerline of a hole seen in section: Centerlines.AddBetweenTwoParallelLines on the two wall edges (the two vertical edges closest to the view centre line).
1714: Dim all As List(Of Double()) = DLines(view)
1715: Dim first As Integer = 0, second As Integer = 0
        For i As Integer = 0 To all.Count - 1
1717: If Math.Abs(all(i)(2) - all(i)(0)) < 0.0000001 AndAlso Math.Abs(all(i)(3) - all(i)(1)) > 0.0000001 Then
1718: If first = 0 OrElse Math.Abs(all(i)(0)) < Math.Abs(all(first - 1)(0)) - 0.0000001 Then
                    second = first
                    first = i + 1
                ElseIf second = 0 OrElse Math.Abs(all(i)(0)) < Math.Abs(all(second - 1)(0)) - 0.0000001 Then
                    second = i + 1
                End If
            End If
        Next
1726: If first = 0 OrElse second = 0 Then Throw New Exception("the section view shows no pair of hole wall edges for a centerline")
        ' Measured on Solid Edge 2026: AddBetweenTwoParallelLines, AddBetweenTwoLines, AddByStart(End) and CenterMarks all raise the TabletPC
        ' inking error and leave the document unsaveable; Add with two points saves and reads back. The line runs along the hole axis (the middle
        ' of the two walls), 2 mm past the walls at both ends, in sheet coordinates (the edge lists are relative to the view origin).
1730: Dim ox, oy As Double
        view.GetOrigin(ox, oy)
1732: Dim axisX As Double = (all(first - 1)(0) + all(second - 1)(0)) / 2
1733: Dim lowY As Double = Math.Min(Math.Min(all(first - 1)(1), all(first - 1)(3)), Math.Min(all(second - 1)(1), all(second - 1)(3)))
1734: Dim highY As Double = Math.Max(Math.Max(all(first - 1)(1), all(first - 1)(3)), Math.Max(all(second - 1)(1), all(second - 1)(3)))
        sh.CenterLines.Add(ox + axisX, oy + lowY - 0.002, 0, ox + axisX, oy + highY + 0.002, 0)
    End Sub
    Private Function DMakeDimension(ByVal sh As Object, ByVal views As List(Of Object), ByVal spec As Dictionary(Of String, Object), ByVal model As String) As Dictionary(Of String, Object)
1738: Dim kind As String = CStr(spec("type"))
1739: stepName = "dimension " & kind & If(DHas(spec, "across"), " across the hole", If(DHas(spec, "between"), " between points", ""))
1740: Dim want As Double = If(DHas(spec, "value"), DNum(spec("value")), 0.0)
1741: Dim view As Object = views(0)
1742: Dim d As Object = Nothing
1743: Dim record As New Dictionary(Of String, Object) From {{"type", kind}, {"want", want}}
1744: If DHas(spec, "view") AndAlso views.Count > 1 Then view = views(views.Count - 1)
1745: If DHas(spec, "across") Then
            ' distance between the two wall edges of the hole in the section view
1747: Dim verticals As New List(Of Integer)()
1748: Dim all As List(Of Double()) = DLines(view)
            For i As Integer = 0 To all.Count - 1
1750: If Math.Abs(all(i)(2) - all(i)(0)) < 0.0000001 AndAlso Math.Abs(Math.Abs(all(i)(3) - all(i)(1)) - 0.01) < 0.00001 AndAlso Math.Abs(all(i)(0)) < want / 1000 * 0.51 Then verticals.Add(i + 1)
            Next
1752: If verticals.Count < 2 Then Throw New Exception("the section view shows " & CStr(verticals.Count) & " hole wall edges, expected 2")
1753: Dim a As Object = view.DVLines2d.Item(verticals(0)), b As Object = view.DVLines2d.Item(verticals(1))
            ' Measured on Solid Edge 2026: with keyPoint False the call reads the whole 10 mm height of the walls, not the gap between them;
            ' with keyPoint True on the lower end point of each wall it reads the gap (5 mm).
1756: Dim xa, ya, xb, yb, xe, ye As Double
            a.GetStartPoint(xa, ya)
            a.GetEndPoint(xe, ye)
1759: If ye < ya Then
                xa = xe
                ya = ye
            End If
            b.GetStartPoint(xb, yb)
            b.GetEndPoint(xe, ye)
1765: If ye < yb Then
                xb = xe
                yb = ye
            End If
            d = sh.Dimensions.AddDistanceBetweenObjects(a, xa, ya, 0, True, b, xb, yb, 0, True)
        ElseIf kind = "radius" Then
            For Each candidate As Object In views
1772: If CInt(candidate.DVCircles2d.Count) > 0 Then view = candidate
            Next
1774: Dim circles As Object = view.DVCircles2d
1775: If CInt(circles.Count) < 1 Then Throw New Exception("the view shows no circle for a radius dimension")
            d = sh.Dimensions.AddRadius(circles.Item(1))
        ElseIf kind = "angle" Then
1778: Dim all As List(Of Double()) = DLines(view)
1779: Dim topIdx As Integer = 0, slopeIdx As Integer = 0
            For i As Integer = 0 To all.Count - 1
1781: Dim l As Double() = all(i)
1782: If Math.Abs(l(3) - l(1)) < 0.0000001 AndAlso (topIdx = 0 OrElse l(1) > all(topIdx - 1)(1)) Then topIdx = i + 1
1783: If Math.Abs(l(3) - l(1)) > 0.0000001 AndAlso Math.Abs(l(2) - l(0)) > 0.0000001 Then slopeIdx = i + 1
            Next
1785: If topIdx = 0 OrElse slopeIdx = 0 Then Throw New Exception("the view has no sloped edge or top edge for an angle")
1786: Dim t As Object = view.DVLines2d.Item(topIdx), s As Object = view.DVLines2d.Item(slopeIdx)
1787: Dim tx, ty, sx, sy As Double
            t.GetStartPoint(tx, ty)
            s.GetEndPoint(sx, sy)
            d = sh.Dimensions.AddAngleBetweenObjects(t, tx, ty, 0, False, s, sx, sy, 0, False)
        ElseIf kind = "aligned" Then
1792: Dim all As List(Of Double()) = DLines(view)
1793: Dim idx As Integer = 0
            For i As Integer = 0 To all.Count - 1
1795: Dim l As Double() = all(i)
1796: If Math.Abs(l(3) - l(1)) > 0.0000001 AndAlso Math.Abs(l(2) - l(0)) > 0.0000001 Then idx = i + 1
            Next
1798: If idx = 0 Then Throw New Exception("the view shows no sloped edge")
            d = sh.Dimensions.AddLength(view.DVLines2d.Item(idx))
        ElseIf DHas(spec, "between") Then
1801: Dim p As Object() = DList(spec("between"))
1802: Dim p0 As Object() = DList(p(0)), p1 As Object() = DList(p(1))
1803: Dim dx As Double = Math.Abs(DNum(p1(0)) - DNum(p0(0))), dy As Double = Math.Abs(DNum(p1(1)) - DNum(p0(1))), dz As Double = Math.Abs(DNum(p1(2)) - DNum(p0(2)))
1804: If model = "D04a" AndAlso Math.Abs(DNum(p0(1)) - 15) < 0.001 AndAlso Math.Abs(DNum(p1(1)) - 15) < 0.001 Then
                For Each candidate As Object In views
1806: If CInt(candidate.DVCircles2d.Count) > 0 Then view = candidate
                Next
                ' hole centre from the back face (x = 0): in the top view, the left edge to the circle centre. Measured on Solid Edge 2026: keyPoint True on both
                ' objects reads the horizontal distance (25); keyPoint False on the edge reads 15 (the distance to the far edge).
1810: Dim circles As Object = view.DVCircles2d
1811: If CInt(circles.Count) < 1 Then Throw New Exception("the view shows no hole circle")
1812: Dim cx, cy As Double
                circles.Item(1).GetCenterPoint(cx, cy)
1814: Dim all As List(Of Double()) = DLines(view)
1815: Dim li As Integer = 0
                For i As Integer = 0 To all.Count - 1
1817: If Math.Abs(all(i)(2) - all(i)(0)) < 0.0000001 AndAlso (li = 0 OrElse all(i)(0) < all(li - 1)(0)) Then li = i + 1
                Next
1819: Dim le As Object = view.DVLines2d.Item(li)
1820: Dim lx, ly As Double
                le.GetStartPoint(lx, ly)
                d = sh.Dimensions.AddDistanceBetweenObjects(le, lx, cy, 0, True, circles.Item(1), cx, cy, 0, True)
            Else
                ' an edge of the model: pick the horizontal / vertical edge of that length, in the view that shows it
1825: Dim horizontal As Boolean = (dx > dz)
1826: Dim length As Double = Math.Max(dx, dz) / 1000
1827: Dim pickView As Object = view
1828: Dim index As Integer = 0
                For Each candidate As Object In views
                    Try
                        index = DLineIndex(candidate, horizontal, length, If(horizontal, "min", If(dz > 0 AndAlso Math.Abs(DNum(p0(0))) < 0.001, "min", "max")))
                        pickView = candidate
                        Exit For
                    Catch
                    End Try
                Next
1837: If index = 0 Then Throw New Exception("no view shows an edge of " & CStr(Math.Max(dx, dz)) & " mm")
                d = sh.Dimensions.AddLength(pickView.DVLines2d.Item(index))
            End If
        Else
            ' linear: width (horizontal) or height (vertical) of the view; without an axis, the bottom horizontal edge of that length
1842: Dim horizontal As Boolean = (Not DHas(spec, "axis")) OrElse (CStr(spec("axis")) = "width")
1843: Dim index As Integer = DLineIndex(view, horizontal, want / 1000, "min")
            d = sh.Dimensions.AddLength(view.DVLines2d.Item(index))
        End If
1846: Dim got As Double = DDimValue(d)
1847: If kind = "angle" Then
            record("got") = got * 180.0 / Math.PI
            record("unit") = "deg"
        Else
            record("got") = got * 1000
            record("unit") = "mm"
        End If
1854: Dim wantCmp As Double = want
1855: If kind = "angle" Then
            ' between the top edge and the sloped edge of the plate: 135 degrees inside the part (45 as the supplement)
1857: Dim g As Double = CDbl(record("got"))
            record("want") = 135.0
1859: If Math.Abs(g - 135.0) > 0.05 AndAlso Math.Abs(g - 45.0) > 0.05 Then Throw New Exception("angle dimension reads " & CStr(Math.Round(g, 4)) & " degrees, expected 135 (or 45)")
        Else
1861: If Math.Abs(CDbl(record("got")) - want) > 0.01 Then Throw New Exception(kind & " dimension reads " & CStr(Math.Round(CDbl(record("got")), 4)) & " mm, expected " & CStr(want) & "; view edges " & DDump(view))
        End If
1863: Return record
    End Function

    Private Sub DDraftRun(ByVal app As Object, ByVal id As String, ByVal data As Dictionary(Of String, Object), ByVal row As Dictionary(Of String, Object))
1867: Dim notes As New List(Of String)()
1868: Dim models As New Dictionary(Of String, Dictionary(Of String, Object))()
        For Each m As Object In DList(data("models"))
1870: Dim md As Dictionary(Of String, Object) = DDict(m)
            models(CStr(md("name"))) = md
            DBuildModel(app, md)
        Next
1874: Dim dft As Object = Nothing
1875: Dim sheetsData As Object() = DList(data("sheets"))
1876: Dim dftPath As String = Path.Combine(RunFolder, id & ".dft")
1877: Dim pdfPath As String = Path.Combine(RunFolder, id & ".pdf")
1878: Dim files As New List(Of String)()
1879: Dim dimRecords As New List(Of Object)()
1880: Dim viewCounts As New List(Of Object)()
1881: Dim extentBefore As String = ""
        Try
1883: stepName = "Documents.Add draft"
            dft = app.Documents.Add("SolidEdge.DraftDocument", DTemplate())
1885: Dim links As New Dictionary(Of String, Object)()
1886: Dim projection As String = ""
            Try
1888: Dim pv As Integer = CInt(dft.FilePreferences.DVProjectionAngle)
                projection = Convert.ToString([Enum].GetName(ApiType("DrawingViewProjectionAngleConstants"), pv)) & "=" & CStr(pv)
            Catch ex As Exception
                projection = "unknown"
            End Try
            notes.Add("projection angle " & projection)
1894: Dim firstAngle As Boolean = projection.ToLowerInvariant().Contains("first")
1895: Dim number As Integer = 0
            For Each s As Object In sheetsData
                number += 1
1898: Dim sd As Dictionary(Of String, Object) = DDict(s)
1899: stepName = "sheet " & CStr(number)
1900: Dim sh As Object
1901: If number = 1 Then
                    sh = dft.ActiveSheet
                Else
                    sh = dft.Sheets.Add("Sheet" & CStr(number), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value)
                    sh.Activate()
                End If
                sh.SheetSetup.SheetSizeOption = DSheetCode(CStr(sd("size")), CStr(sd("orientation")))
1908: Dim w As Double = CDbl(sh.SheetSetup.SheetWidth), h As Double = CDbl(sh.SheetSetup.SheetHeight)
1909: Dim modelName As String = CStr(sd("model"))
1910: Dim model As Dictionary(Of String, Object) = models(modelName)
1911: Dim modelPath As String = Path.Combine(RunFolder, CStr(model("file")))
1912: If Not links.ContainsKey(modelPath) Then links(modelPath) = dft.ModelLinks.Add(modelPath)
1913: Dim ml As Object = links(modelPath)
1914: Dim isAssembly As Boolean = (CStr(model("kind")) = "assembly")
1915: Dim viewObjs As New List(Of Object)()
1916: Dim baseView As Object = Nothing
1917: Dim baseScale As Double = 1.0
1918: Dim bw As Double = 0, bh As Double = 0
1919: Dim bx As Double = 0, by As Double = h * 0.5
                For Each vv As Object In DList(sd("views"))
1921: Dim v As Dictionary(Of String, Object) = DDict(vv)
1922: Dim t As String = CStr(v("type"))
1923: stepName = "sheet " & CStr(number) & " view " & t
1924: Dim scale As Double = If(DHas(v, "scale"), DScale(v("scale")), baseScale)
1925: Dim dv As Object = Nothing
1926: If t = "base" Then
1927: Dim orient As Integer = 4
1928: If DHas(v, "orientation") Then
1929: Dim o As String = CStr(v("orientation"))
1930: If o = "Top" Then orient = 1
1931: If o = "Front" Then orient = 4
                        ElseIf modelName = "D06a" Then
                            orient = 1
                        End If
                        bx = 0.05 + 0.04
1936: If baseView Is Nothing AndAlso viewObjs.Count = 0 Then
                            bx = If(w > 0.25, w * 0.30, w * 0.38)
                        End If
1939: If isAssembly Then
                            dv = sh.DrawingViews.AddAssemblyView(ml, orient, scale, bx, by, 0, "", False, 0)
                        Else
                            dv = sh.DrawingViews.AddPartView(ml, orient, scale, bx, by, 0)
                        End If
1944: If baseView Is Nothing Then
                            baseView = dv
                            baseScale = scale
                        End If
1948: Dim x0, y0, x1, y1 As Double
                        dv.Range(x0, y0, x1, y1)
                        bw = x1 - x0
                        bh = y1 - y0
                    ElseIf t = "projected" Then
1953: If baseView Is Nothing Then Throw New Exception("a projected view needs a base view")
1954: Dim ratio As Double = scale / baseScale
1955: Dim fold As Integer
1956: Dim px As Double, py As Double
1957: Dim dir As String = If(DHas(v, "direction"), CStr(v("direction")), If(CStr(v("orientation")) = "Top", "vertical", If(CStr(v("orientation")) = "Right", "beside", "iso")))
1958: If dir = "iso" Then
                            dv = sh.DrawingViews.AddPartView(ml, 9, scale, w * 0.75, h * 0.62, 0)
                        Else
1961: Dim wantTop As Boolean = (dir = "vertical")
1962: If wantTop Then
                                fold = If(firstAngle AndAlso DHas(v, "orientation"), 2, 1)
                                px = bx
                                py = by + If(fold = 1, 1, -1) * (bh / 2 + Math.Max(bw, bh) * ratio / 2 + 0.02)
                            Else
                                fold = If(firstAngle AndAlso DHas(v, "orientation"), 4, 3)
                                px = bx + If(fold = 3, 1, -1) * (bw / 2 + Math.Max(bw, bh) * ratio / 2 + 0.02)
                                py = by
                            End If
                            dv = sh.DrawingViews.AddByFold(baseView, fold, px, py)
1972: If Math.Abs(ratio - 1.0) > 0.000001 Then
                                dv.ScaleFactor = scale
                            End If
                        End If
                    ElseIf t = "section" Then
1977: Dim cp As Object = baseView.CuttingPlanes.Add()
1978: Dim bx0, by0 As Double
                        baseView.GetOrigin(bx0, by0)
1980: Dim lx As Double = bx0 + DNum(DDict(v("line"))("x")) / 1000 * baseScale
                        cp.Profile.Lines2d.AddBy2Points(lx, by0 - bh / 2 - 0.01, lx, by0 + bh / 2 + 0.01)
                        cp.Caption = "A"
                        dv = cp.CreateView(0)
                        dv.SetOrigin(bx0 + bw / 2 + 0.04 + bw / 2, by0)
                    ElseIf t = "detail" Then
1986: Dim bx0, by0 As Double
                        baseView.GetOrigin(bx0, by0)
1988: Dim radius As Double = DNum(v("diameter")) / 2000 * baseScale
1989: Dim cx As Double = bx0 + bw / 2, cy As Double = by0 + bh / 2
                        dv = sh.DrawingViews.AddDetailView(baseView, cx, cy, radius, scale, bx0 + bw / 2 + 0.05, by0 + bh / 2 + 0.03, False)
                    Else
1992: Throw New Exception("view type " & t)
                    End If
                    viewObjs.Add(dv)
1995: If DHas(v, "labels") AndAlso CBool(v("labels")) Then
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
2010: stepName = "sheet " & CStr(number) & " dimension"
2011: Dim spec As Dictionary(Of String, Object) = DDict(dd)
2012: Dim target As New List(Of Object)()
2013: If DHas(spec, "view") AndAlso viewObjs.Count > 1 Then target.Add(viewObjs(0))
                    target.Add(viewObjs(If(DHas(spec, "view") AndAlso viewObjs.Count > 1, viewObjs.Count - 1, 0)))
2015: If Not DHas(spec, "view") Then
                        target.Clear()
                        For Each vo As Object In viewObjs
                            target.Add(vo)
                        Next
                    End If
                    dimRecords.Add(DMakeDimension(sh, target, spec, modelName))
                Next
                For Each cc As Object In DList(sd("centerlines"))
2024: stepName = "sheet " & CStr(number) & " centerline"
2025: Dim cview As Object = viewObjs(viewObjs.Count - 1)
                    DMakeHoleCenterline(sh, cview)
                Next
2028: If DHas(sd, "note") Then
2029: stepName = "sheet " & CStr(number) & " note"
2030: Dim note As Dictionary(Of String, Object) = DDict(sd("note"))
2031: Dim x0, y0, x1, y1 As Double
                    baseView.Range(x0, y0, x1, y1)
2033: Dim topIdx As Integer = 0
2034: Dim allLines As List(Of Double()) = DLines(baseView)
                    For i As Integer = 0 To allLines.Count - 1
2036: If Math.Abs(allLines(i)(3) - allLines(i)(1)) < 0.0000001 AndAlso (topIdx = 0 OrElse allLines(i)(1) > allLines(topIdx - 1)(1)) Then topIdx = i + 1
                    Next
2038: If topIdx = 0 Then Throw New Exception("the base view has no horizontal top edge")
2039: Dim tl As Object = baseView.DVLines2d.Item(topIdx)
2040: Dim tx, ty As Double
                    tl.GetStartPoint(tx, ty)
                    ' The note: a rectangle balloon whose text is the note and whose leader ends on the top edge. Measured on Solid Edge 2026:
                    ' Leaders.Add leaves the document unsaveable (TabletPC inking error), the rectangle balloon saves, exports to PDF and reads back.
2044: Dim balloonTypes As Type = ApiType("DimBalloonTypeConstants")
2045: Dim calloutType As Object = [Enum].Parse(balloonTypes, "igDimBalloonRectangle")
                    notes.Add("note drawn as a rectangle balloon with a leader to the top edge")
2047: Dim bal As Object = sh.Balloons.AddByTerminator(tl, (x0 + x1) / 2, ty, 0, True)
                    bal.BalloonType = CInt(calloutType)
                    bal.BalloonText = CStr(note("text"))
                    bal.SetFreeSpacePoint(x1 + 0.03, y1 + 0.02, 0)
                End If
2052: If DHas(sd, "parts_list") Then
2053: stepName = "sheet " & CStr(number) & " parts list"
2054: Dim pls As Object = Nothing
2055: Dim last As String = ""
                    For Each holder As Object In New Object() {dft, sh, baseView}
                        Try
                            pls = holder.PartsLists
2059: If pls IsNot Nothing Then Exit For
                        Catch ex As Exception
                            last = ex.Message
                        End Try
                    Next
2064: If pls Is Nothing Then Throw New Exception("no PartsLists collection on the draft document, sheet or view: " & last)
2065: Dim balloons As Integer = If(DList(sd("balloons")).Length > 0, 1, 0)
2066: Dim pl As Object = pls.Add(baseView, "", balloons, 1)
                    pl.SetOrigin(w - 0.12, h - 0.03)
                    pl.Update()
                End If
            Next
2071: If DHas(data, "edit") Then
2072: stepName = "edit the part and update the drawing"
2073: Dim edit As Dictionary(Of String, Object) = DDict(data("edit"))
2074: Dim v1 As Object = dft.Sheets.Item(1).DrawingViews.Item(1)
2075: Dim a0, b0, a1, b1 As Double
                v1.Range(a0, b0, a1, b1)
                extentBefore = CStr(Math.Round((a1 - a0) * 1000, 3)) & " x " & CStr(Math.Round((b1 - b0) * 1000, 3))
2078: Dim partFile As String = Path.Combine(RunFolder, CStr(DDict(DList(data("models"))(0))("file")))
2079: Dim partDoc As Object = app.Documents.Open(partFile)
                Try
2081: Dim ext As Object = partDoc.Models.Item(1).ExtrudedProtrusions.Item(1)
                    Try
                        ext.Depth = DNum(edit("distance")) / 1000
                    Catch ex As Exception
2085: Dim names As New List(Of String)()
                        For Each mi As System.Reflection.MemberInfo In ApiType("ExtrudedProtrusion").GetMembers()
2087: If System.Text.RegularExpressions.Regex.IsMatch(mi.Name, "Depth|Length|Distance|Extent|Dimension|Offset") Then names.Add(mi.Name)
                        Next
2089: Throw New Exception("ExtrudedProtrusion length not settable (" & ex.Message & "); members: " & String.Join(" ", names.ToArray()))
                    End Try
2091: BlankProperties(partDoc)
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
2104: Dim extentAfter As String = CStr(Math.Round((a1 - a0) * 1000, 3)) & " x " & CStr(Math.Round((b1 - b0) * 1000, 3))
                notes.Add("view extent before the part edit " & extentBefore & " mm, after " & extentAfter & " mm")
2106: If extentBefore = extentAfter Then Throw New Exception("the drawing view did not change when its part was edited (" & extentBefore & " mm)")
            End If
            ' title block fields: the recipe's own values; author and company are the fixed builder identity
2109: stepName = "title block"
2110: BlankProperties(dft)
            dft.SummaryInfo.Author = "Fixture Builder"
            dft.SummaryInfo.Company = "Fixture Builder"
2113: Dim tb2 As Object = data("title_block")
2114: If TypeOf tb2 Is Dictionary(Of String, Object) Then
2115: Dim t2 As Dictionary(Of String, Object) = DDict(tb2)
2116: If DHas(t2, "title") Then dft.SummaryInfo.Title = CStr(t2("title"))
2117: If DHas(t2, "part_number") Then dft.SummaryInfo.DocumentNumber = CStr(t2("part_number"))
2118: If DHas(t2, "designer") Then dft.SummaryInfo.Manager = CStr(t2("designer"))
            End If
2120: stepName = "SaveAs draft"
            dft.SaveAs(dftPath)
            files.Add(id & ".dft")
2123: stepName = "SaveAs PDF"
            dft.SaveAs(pdfPath)
            files.Add(id & ".pdf")
2126: If DHas(data, "export") Then
2127: stepName = "export DXF"
                files.AddRange(DExportDxf(dft, id, sheetsData.Length))
            End If
        Finally
2131: If dft IsNot Nothing Then dft.Close(False, System.Reflection.Missing.Value, False)
        End Try
2133: stepName = "draft readback"
2134: Dim problems As List(Of String) = DReadback(app, id, dftPath, data, dimRecords, notes, pdfPath)
2135: Dim pdfInfo As New FileInfo(pdfPath)
2136: If Not pdfInfo.Exists OrElse pdfInfo.Length < 600 Then problems.Add("the exported PDF is empty (" & CStr(If(pdfInfo.Exists, pdfInfo.Length, -1)) & " bytes)")
        row("measured") = New Dictionary(Of String, Object) From {{"sheets", sheetsData.Length}, {"views", viewCounts.ToArray()}, {"dimensions", dimRecords.ToArray()}, {"pdf_bytes", pdfInfo.Length}}
        row("observations") = notes.ToArray()
2139: If problems.Count > 0 Then
            row("status") = "fail"
            row("mismatches") = problems
2142: Throw New Exception(String.Join("; ", problems.ToArray()))
        End If
        For Each m As Object In DList(data("models"))
2145: Dim md As Dictionary(Of String, Object) = DDict(m)
            For Each part As Object In DList(md("parts"))
                files.Add(CStr(DDict(part)("id")) & ".par")
            Next
2149: If CStr(md("kind")) = "assembly" Then files.Add(CStr(md("file")))
        Next
        row("files") = files.ToArray()
    End Sub
    Private Function DExportDxf(ByVal dft As Object, ByVal id As String, ByVal sheetCount As Integer) As List(Of String)
2154: Dim made As New List(Of String)()
2155: If sheetCount <= 1 Then
            dft.SaveCopyAs(Path.Combine(RunFolder, id & ".dxf"))
            made.Add(id & ".dxf")
        Else
2159: Dim folder As String = Path.Combine(RunFolder, id & "-dxf")
            Directory.CreateDirectory(folder)
            For n As Integer = 1 To sheetCount
                dft.Sheets.Item(n).Activate()
                dft.SaveCopyAs(Path.Combine(folder, id & "-sheet" & CStr(n) & ".dxf"))
            Next
2165: Dim asm As System.Reflection.Assembly = System.Reflection.Assembly.Load("System.IO.Compression.FileSystem, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b77a5c561934e089")
2166: Dim zipType As Type = asm.GetType("System.IO.Compression.ZipFile")
            zipType.GetMethod("CreateFromDirectory", New Type() {GetType(String), GetType(String)}).Invoke(Nothing, New Object() {folder, Path.Combine(RunFolder, id & ".zip")})
            made.Add(id & ".zip")
        End If
        For Each f As String In made
2171: If New FileInfo(Path.Combine(RunFolder, f)).Length = 0 Then Throw New Exception("export " & f & " is empty")
        Next
2173: Return made
    End Function
    Private Function DReadback(ByVal app As Object, ByVal id As String, ByVal path As String, ByVal data As Dictionary(Of String, Object), ByVal dimRecords As List(Of Object), ByVal notes As List(Of String), ByVal pdfPath As String) As List(Of String)
2176: Dim problems As New List(Of String)()
2177: Dim doc As Object = Nothing
        Try
2179: doc = app.Documents.Open(path)
2180: Dim sheetsData As Object() = DList(data("sheets"))
2181: Dim sheetCount As Integer = CInt(doc.Sheets.Count)
2182: Dim workSheets As New List(Of Object)()
            For i As Integer = 1 To sheetCount
2184: Dim sh As Object = doc.Sheets.Item(i)
2185: If CInt(sh.SectionType) = 0 Then workSheets.Add(sh)
            Next
2187: If workSheets.Count <> sheetsData.Length Then problems.Add("sheets: read back " & CStr(workSheets.Count) & ", expected " & CStr(sheetsData.Length))
2188: Dim dimsTotal As Integer = 0
            For i As Integer = 0 To Math.Min(workSheets.Count, sheetsData.Length) - 1
2190: Dim sh As Object = workSheets(i)
2191: Dim sd As Dictionary(Of String, Object) = DDict(sheetsData(i))
2192: Dim expectViews As Integer = DList(sd("views")).Length
2193: Dim gotViews As Integer = CInt(sh.DrawingViews.Count)
2194: If gotViews <> expectViews Then problems.Add("sheet " & CStr(i + 1) & " views: read back " & CStr(gotViews) & ", expected " & CStr(expectViews))
2195: Dim code As Integer = DSheetCode(CStr(sd("size")), CStr(sd("orientation")))
2196: If CInt(sh.SheetSetup.SheetSizeOption) <> code Then problems.Add("sheet " & CStr(i + 1) & " size code: read back " & CStr(sh.SheetSetup.SheetSizeOption) & ", expected " & CStr(code))
2197: Dim types As New List(Of String)()
                For k As Integer = 1 To gotViews
2199: Dim vw As Object = sh.DrawingViews.Item(k)
2200: Dim cap As String = ""
2201: If CInt(vw.DrawingViewType) = 4 Then
                        Try
                            cap = " caption " & CStr(vw.CaptionDisplayedTextPrimary)
                        Catch ex As Exception
                        End Try
                    End If
                    types.Add(CStr(CInt(vw.DrawingViewType)) & "@" & CStr(Math.Round(CDbl(vw.ScaleFactor), 4)) & cap)
                Next
                notes.Add("sheet " & CStr(i + 1) & " " & CStr(sd("size")) & " " & CStr(sd("orientation")) & " " & CStr(Math.Round(CDbl(sh.SheetSetup.SheetWidth) * 1000, 1)) & "x" & CStr(Math.Round(CDbl(sh.SheetSetup.SheetHeight) * 1000, 1)) & " mm, view type@scale: " & String.Join(", ", types.ToArray()))
2210: Dim expectScales As New List(Of Double)()
2211: Dim baseScale As Double = 1.0
                For Each vv As Object In DList(sd("views"))
2213: Dim v As Dictionary(Of String, Object) = DDict(vv)
2214: If DHas(v, "scale") Then
                        expectScales.Add(DScale(v("scale")))
2216: If CStr(v("type")) = "base" Then baseScale = DScale(v("scale"))
                    ElseIf CStr(v("type")) = "projected" OrElse CStr(v("type")) = "section" Then
                        expectScales.Add(baseScale)
                    End If
                Next
2221: Dim expectCenterlines As Integer = DList(sd("centerlines")).Length
2222: If expectCenterlines > 0 AndAlso CInt(sh.CenterLines.Count) <> expectCenterlines Then problems.Add("sheet " & CStr(i + 1) & " centerlines: read back " & CStr(sh.CenterLines.Count) & ", expected " & CStr(expectCenterlines))
2223: Dim gotDims As Integer = CInt(sh.Dimensions.Count)
                dimsTotal += gotDims
2225: Dim expectDims As Integer = DList(sd("dimensions")).Length
2226: If gotDims <> expectDims Then problems.Add("sheet " & CStr(i + 1) & " dimensions: read back " & CStr(gotDims) & ", expected " & CStr(expectDims))
2227: If DHas(sd, "note") Then
2228: Dim found As Boolean = False
                    For k As Integer = 1 To CInt(sh.Balloons.Count)
2230: If CStr(sh.Balloons.Item(k).BalloonText).Contains(CStr(DDict(sd("note"))("text"))) Then found = True
                    Next
2232: If Not found Then problems.Add("note text " & CStr(DDict(sd("note"))("text")) & " not found on the reopened sheet")
                End If
2234: If DHas(sd, "parts_list") Then
2235: Dim plc As Integer = 0
                    For Each holder As Object In New Object() {doc, sh}
                        Try
                            plc = Math.Max(plc, CInt(holder.PartsLists.Count))
                        Catch ex As Exception
                        End Try
                    Next
2242: If plc < 1 Then problems.Add("parts list missing after reopen")
2243: Dim expectBalloons As Integer = DList(sd("balloons")).Length
2244: If expectBalloons > 0 Then
2245: Dim bc As Integer = CInt(sh.Balloons.Count)
2246: If bc < expectBalloons Then problems.Add("balloons: read back " & CStr(bc) & ", expected " & CStr(expectBalloons))
                    End If
                End If
                ' dimension values as stored
2250: Dim stored As New List(Of String)()
                For k As Integer = 1 To gotDims
2252: Dim dm As Object = sh.Dimensions.Item(k)
                    stored.Add(CStr(Math.Round(CDbl(dm.Value) * 1000, 4)))
                Next
                notes.Add("sheet " & CStr(i + 1) & " dimension values as stored (m x 1000; an angle is in radians x 1000): " & String.Join(", ", stored.ToArray()))
2256: Dim recorded As Integer = 0
                For Each rec As Object In dimRecords
                    recorded += 1
                Next
            Next
2261: Dim tbd As Object = data("title_block")
2262: If TypeOf tbd Is Dictionary(Of String, Object) Then
2263: Dim t2 As Dictionary(Of String, Object) = DDict(tbd)
2264: If DHas(t2, "title") AndAlso CStr(doc.SummaryInfo.Title) <> CStr(t2("title")) Then problems.Add("title: read back " & CStr(doc.SummaryInfo.Title) & ", expected " & CStr(t2("title")))
2265: If DHas(t2, "part_number") AndAlso CStr(doc.SummaryInfo.DocumentNumber) <> CStr(t2("part_number")) Then problems.Add("part number: read back " & CStr(doc.SummaryInfo.DocumentNumber) & ", expected " & CStr(t2("part_number")))
2266: If DHas(t2, "designer") AndAlso CStr(doc.SummaryInfo.Manager) <> CStr(t2("designer")) Then problems.Add("designer: read back " & CStr(doc.SummaryInfo.Manager) & ", expected " & CStr(t2("designer")))
            End If
            notes.Add("author/company read back: " & CStr(doc.SummaryInfo.Author) & " / " & CStr(doc.SummaryInfo.Company))
2269: If DHas(data, "edit") Then
                ' Measured on Solid Edge 2026: a PDF saved from the drawing in the session that updated it after a part edit is 16 bytes;
                ' the same export from the reopened drawing is the full page.
                doc.UpdateAll(True)
2273: doc.SaveAs(pdfPath)
            End If
        Finally
2276: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
        End Try
2278: Return problems
    End Function

    Public Sub Run(ByVal output As String, ByVal payload As String)
2282: Dim app As Object = System.Runtime.InteropServices.Marshal.GetActiveObject("SolidEdge.Application")
2283: Dim oldAlerts As Boolean = CBool(app.DisplayAlerts)
2284: Dim serializer As New JavaScriptSerializer()
        serializer.MaxJsonLength = Integer.MaxValue
2286: Dim rows As New List(Of Object)()
        acceptedMeasurements.Clear()
        Try
            app.DisplayAlerts = False
2290: Dim version As String = CStr(app.Version)
2291: Dim parts As String() = version.Split("."c)
2292: If parts.Length <> 4 Then Throw New Exception("Expected Solid Edge aa.bb.cc.dd version")
2293: Dim build As String = parts(2) & "." & parts(3)
            ' Never reuse, empty or overwrite an existing folder: take the first free build_solidedge-<version>[-n].
2295: Dim stem As String = "build_solidedge-SolidEdge-" & BuilderVersion
2296: Dim attempt As Integer = 1
            Do
                RunFolder = Path.Combine(output, If(attempt = 1, stem, stem & "-" & CStr(attempt)))
2299: If Not Directory.Exists(RunFolder) AndAlso Not File.Exists(RunFolder) AndAlso Not File.Exists(RunFolder & ".zip") Then Exit Do
                attempt += 1
            Loop
            Directory.CreateDirectory(RunFolder)
            RunFolder = Path.GetFullPath(RunFolder)
            LogMessage("Output folder: " & RunFolder)
            For Each design As Object In CType(serializer.DeserializeObject(payload), Object())
2306: Dim id As String = CStr(design("id"))
                currentRecipe=id
2308: Dim row As New Dictionary(Of String, Object) From {{"id", id}, {"app", "SolidEdge"}, {"version", version}, {"build", build}, {"output", System.IO.Path.GetFileName(RunFolder)}, {"status", "not_scripted"}, {"error", CStr(design("why_not"))}, {"files", New String() {}}, {"seconds", 0.0}}
2309: Dim nativeSuffix As String = CStr(design("suffix"))
2310: Dim clock As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
2311: Dim doc As Object = Nothing
                Try
2313: If CBool(design("scripted")) AndAlso design.ContainsKey("draft") Then
                        DDraftRun(app, id, CType(design("draft"), Dictionary(Of String, Object)), row)
                        row("status") = "ok"
                        row("error") = ""
                    ElseIf CBool(design("scripted")) Then
2318: stepName = "Documents.Add"
2319: doc = app.Documents.Add(CStr(design("progid")))
2320: stepName = "ModelingMode"
2321: If CStr(design("suffix")) <> ".asm" Then doc.ModelingMode = 2
2322: stepName = "runtime interop"
                        InitializeInterop(app)
2324: If nativeSuffix=".asm" Then
                            stepName="privacy/initial assembly save"
2326: BlankProperties(doc)
2327: doc.SaveAs(Path.Combine(RunFolder,id & nativeSuffix))
                        End If
2329: BuildDesign(doc, id)
2330: If nativeSuffix=".asm" Then row("measured")=New Dictionary(Of String,Object) From {{"components",CInt(doc.Occurrences.Count)},{"relationships",CInt(doc.Relations3d.Count)},{"joints",jointRecords.ToArray()}}
2331: stepName = "measure/expect"
2332: If nativeSuffix <> ".asm" Then
2333: Dim measured As Dictionary(Of String, Object) = MeasurePart(doc)
2334: If nativeSuffix=".psm" Then MeasureSheet(doc,measured)
                            row("measured") = measured
2336: Dim misses As List(Of String) = CompareExpected(measured, design("expect"))
                            CompareTwin(id,measured,design("expect"),misses)
                            row("mismatches") = misses
2339: If misses.Count > 0 Then
                                row("status") = "fail"
2341: Throw New Exception(String.Join("; ", misses.ToArray()))
                            End If
                        End If
2344: stepName = "privacy/native"
2345: BlankProperties(doc)
2346: stepName = "SaveAs/native"
2347: doc.SaveAs(Path.Combine(RunFolder, id & nativeSuffix))
2348: stepName = "privacy/STEP"
2349: BlankProperties(doc)
2350: stepName = "SaveAs/STEP"
2351: doc.SaveAs(Path.Combine(RunFolder, id & ".step"))
                        For Each suffix As String In New String() {nativeSuffix, ".step"}
2353: Dim saved As New FileInfo(Path.Combine(RunFolder, id & suffix))
2354: If Not saved.Exists OrElse saved.Length = 0 Then Throw New Exception("Save did not produce " & id & suffix)
                        Next
                        row("status") = "ok"
                        row("error") = ""
                        row("files") = New String() {id & nativeSuffix, id & ".step"}
2359: If nativeSuffix<>".asm" Then acceptedMeasurements(id)=CType(row("measured"),Dictionary(Of String,Object))
                    End If
                Catch ex As Exception
                    LogDispatchFailure(ex, stepName)
2363: Dim location As Integer = Erl()
2364: If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
2365: Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex)
                    File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
2367: If CStr(row("status")) <> "fail" Then row("status") = If(ex.Data.Contains("ExpectationMismatch"),"fail",If(ex.Data.Contains("NotScripted"),"not_scripted","failed"))
2368: If nativeSuffix=".asm" Then row("joints")=jointRecords.ToArray()
                    row("error") = If(ex.Data.Contains("NotScripted"), SafeError(ex), errorText)
                Finally
2371: If doc IsNot Nothing Then
                        Try
2373: stepName = "Close"
2374: doc.Close(False, System.Reflection.Missing.Value, False)
                        Catch ex As Exception
2376: Dim errorText As String = id & ": Close: line " & CStr(Erl()) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = If(CStr(row("error")) = "", errorText, CStr(row("error")) & "; " & errorText)
                        End Try
                    End If
2382: If CStr(row("status")) = "ok" AndAlso nativeSuffix <> ".dft" Then
                        Try
                            Readback(app, id, nativeSuffix, row)
                        Catch ex As Exception
2386: Dim location As Integer = Erl()
2387: If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
2388: Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = errorText
                        End Try
                    End If
2394: If CStr(row("status")) = "failed" OrElse CStr(row("status")) = "fail" OrElse (CStr(row("status")) = "not_scripted" AndAlso CBool(design("scripted"))) Then
                        ' Close first: Windows may lock a partially saved document.
                        For Each suffix As String In New String() {nativeSuffix, ".step", ".pdf", ".dxf", ".zip"}
                            Try
                                File.Delete(Path.Combine(RunFolder, id & suffix))
                            Catch ex As Exception
2400: Dim errorText As String = id & ": cleanup: line " & CStr(Erl()) & ": " & SafeError(ex)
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
2422: Dim arc10, arc6, arc8, axial18, axis12, axis7, axisline11, axisline6, bend18, bend21, bend34, chamfer14, chamfer15, chamfer16, circle10, circle14, circle15, circle16, circle4, circle5, componentmodel12, componentmodel15, componentmodel19, componentmodel22, componentmodel6, componentmodel9, corner13, diagnostic13, diagnostic16, dimension11, dimension12, dimension13, dimension14, dimension15, dimension16, dimension17, dimension18, dimension19, dimension20, dimension21, dimension22, dimension24, dimension25, dimension28, dimension29, dimension5, dimension6, dimension7, dimension8, dimension9, edge10, edge12, edge13, edge14, edge15, edge16, edge23, edge26, edge27, edge28, edge29, edge7, extent13, face10, face12, face13, face14, face15, face16, face17, face19, face20, face23, face7, face9, feature10, feature12, feature14, feature16, feature18, feature19, feature20, feature22, feature24, feature25, feature27, feature31, feature7, feature8, feature9, filename1, filename4, flange14, flange17, ground3, ground6, hem17, hole16, hole19, hole20, hole24, hole26, holedata15, holedata18, holedata19, holedata23, holedata25, line10, line11, line12, line13, line14, line15, line16, line17, line18, line19, line20, line21, line22, line23, line24, line25, line26, line27, line4, line5, line6, line7, line8, line9, mirror20, mirror27, mirror28, mirror33, model, occurrence2, occurrence5, path1, pattern19, pattern22, pattern23, plane1, plane10, plane11, plane12, plane13, plane14, plane15, plane16, plane17, plane18, plane19, plane2, plane20, plane21, plane22, plane24, plane25, plane26, plane27, plane3, plane32, plane4, plane5, point13, point16, point17, point21, point23, profile12, profile13, profile14, profile15, profile16, profile19, profile20, profile22, profile23, profile3, profile4, profile7, ps11, ps12, ps13, ps14, ps15, ps18, ps19, ps2, ps21, ps22, ps3, ps6, rebend20, rebend33, reference11, reference14, reference17, reference21, reference24, reference8, relation12, relation25, round13, round14, round15, round16, round17, round30, spline4, thinwall13, unbend16, validation10, validation12, validation14, validation16, validation17, validation18, validation21, validation22, validation23, validation24, validation26, validation30, validation5, validation6, validation7, validation8, vertex14, vertex15, volume11, volume12, volume13, volume14, volume15, volume16, volume17, volume18, volume19, volume20, volume21, volume22, volume23, volume24, volume25, volume26, volume27, volume28, volume29, volume31, volume32, volume34, volume35, volume6, volume7, volume8, volume9, width114, width215 As Object
2423: Dim array1, array10, array100, array101, array102, array103, array104, array105, array106, array107, array108, array109, array11, array110, array111, array112, array113, array114, array115, array116, array117, array118, array119, array12, array120, array121, array122, array123, array124, array125, array126, array127, array128, array129, array13, array130, array131, array132, array133, array134, array135, array136, array137, array138, array139, array14, array140, array141, array142, array143, array144, array145, array146, array147, array148, array149, array15, array150, array151, array152, array153, array154, array155, array156, array157, array158, array159, array16, array160, array161, array162, array163, array164, array165, array166, array167, array168, array169, array17, array170, array171, array172, array173, array174, array175, array176, array177, array178, array179, array18, array180, array181, array182, array183, array184, array185, array186, array187, array188, array189, array19, array190, array191, array192, array193, array194, array195, array196, array197, array198, array199, array2, array20, array200, array201, array202, array203, array204, array205, array206, array207, array208, array209, array21, array210, array211, array212, array213, array214, array215, array216, array22, array23, array24, array25, array26, array27, array28, array29, array3, array30, array31, array32, array33, array34, array35, array36, array37, array38, array39, array4, array40, array41, array42, array43, array44, array45, array46, array47, array48, array49, array5, array50, array51, array52, array53, array54, array55, array56, array57, array58, array59, array6, array60, array61, array62, array63, array64, array65, array66, array67, array68, array69, array7, array70, array71, array72, array73, array74, array75, array76, array77, array78, array79, array8, array80, array81, array82, array83, array84, array85, array86, array87, array88, array89, array9, array90, array91, array92, array93, array94, array95, array96, array97, array98, array99 As Array
        Try
        flangeDiagnosticText = ""
        jointRecords.Clear()
        Select Case id
            Case "P01a"
2429: stepName = "helpers.BasePlane"
2430: plane1 = BasePlane(doc, "XY")
2431: stepName = "doc.ProfileSets.Add"
2432: ps2 = doc.ProfileSets.Add()
2433: stepName = "ps2.Profiles.Add"
2434: profile3 = ps2.Profiles.Add(plane1)
2435: stepName = "profile3.Lines2d.AddBy2Points"
2436: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2437: stepName = "profile3.Lines2d.AddBy2Points"
2438: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2439: stepName = "profile3.Lines2d.AddBy2Points"
2440: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2441: stepName = "profile3.Lines2d.AddBy2Points"
2442: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2443: stepName = "profile3.Relations2d.AddKeypoint"
2444: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2445: stepName = "profile3.Relations2d.AddKeypoint"
2446: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2447: stepName = "profile3.Relations2d.AddKeypoint"
2448: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2449: stepName = "profile3.Relations2d.AddKeypoint"
2450: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2451: stepName = "profile3.Relations2d.AddFix"
2452: profile3.Relations2d.AddFix(line4)
2453: stepName = "profile3.Relations2d.AddFix"
2454: profile3.Relations2d.AddFix(line6)
2455: stepName = "profile3.Dimensions.Constraint"
2456: profile3.Dimensions.Constraint = False
2457: stepName = "profile3.Dimensions.AddLength"
2458: dimension8 = profile3.Dimensions.AddLength(line4)
2459: stepName = "profile3.Dimensions.AddLength"
2460: dimension9 = profile3.Dimensions.AddLength(line5)
2461: stepName = "profile3.End"
2462: validation10 = profile3.[End](12)
2463: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2464: stepName = "profile3.Visible"
2465: profile3.Visible = False
2466: stepName = "helpers.BodyVolume"
2467: volume11 = BodyVolume(doc)
2468: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2469: array1 = TypedArray("Profile", New Object() {profile3})
2470: model = doc.Models.AddFiniteExtrudedProtrusion(1, array1, PlaneSide(plane1, 2, 2), 0.01)
2471: stepName = "helpers.CheckFeature"
2472: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2473: stepName = "model.ExtrudedProtrusions.Item"
2474: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P01b"
2476: stepName = "helpers.BasePlane"
2477: plane1 = BasePlane(doc, "XY")
2478: stepName = "doc.ProfileSets.Add"
2479: ps2 = doc.ProfileSets.Add()
2480: stepName = "ps2.Profiles.Add"
2481: profile3 = ps2.Profiles.Add(plane1)
2482: stepName = "profile3.Lines2d.AddBy2Points"
2483: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2484: stepName = "profile3.Lines2d.AddBy2Points"
2485: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2486: stepName = "profile3.Lines2d.AddBy2Points"
2487: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2488: stepName = "profile3.Lines2d.AddBy2Points"
2489: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2490: stepName = "profile3.Relations2d.AddKeypoint"
2491: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2492: stepName = "profile3.Relations2d.AddKeypoint"
2493: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2494: stepName = "profile3.Relations2d.AddKeypoint"
2495: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2496: stepName = "profile3.Relations2d.AddKeypoint"
2497: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2498: stepName = "profile3.Relations2d.AddFix"
2499: profile3.Relations2d.AddFix(line4)
2500: stepName = "profile3.Relations2d.AddFix"
2501: profile3.Relations2d.AddFix(line6)
2502: stepName = "profile3.Dimensions.Constraint"
2503: profile3.Dimensions.Constraint = False
2504: stepName = "profile3.Dimensions.AddLength"
2505: dimension8 = profile3.Dimensions.AddLength(line4)
2506: stepName = "profile3.Dimensions.AddLength"
2507: dimension9 = profile3.Dimensions.AddLength(line5)
2508: stepName = "profile3.End"
2509: validation10 = profile3.[End](12)
2510: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2511: stepName = "profile3.Visible"
2512: profile3.Visible = False
2513: stepName = "helpers.BodyVolume"
2514: volume11 = BodyVolume(doc)
2515: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2516: array2 = TypedArray("Profile", New Object() {profile3})
2517: model = doc.Models.AddFiniteExtrudedProtrusion(1, array2, PlaneSide(plane1, 2, 2), 0.012)
2518: stepName = "helpers.CheckFeature"
2519: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2520: stepName = "model.ExtrudedProtrusions.Item"
2521: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P02a"
2523: stepName = "helpers.BasePlane"
2524: plane1 = BasePlane(doc, "XZ")
2525: stepName = "doc.ProfileSets.Add"
2526: ps2 = doc.ProfileSets.Add()
2527: stepName = "ps2.Profiles.Add"
2528: profile3 = ps2.Profiles.Add(plane1)
2529: stepName = "profile3.Lines2d.AddBy2Points"
2530: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
2531: stepName = "profile3.Lines2d.AddBy2Points"
2532: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
2533: stepName = "profile3.Lines2d.AddBy2Points"
2534: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
2535: stepName = "profile3.Lines2d.AddBy2Points"
2536: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
2537: stepName = "profile3.Relations2d.AddKeypoint"
2538: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2539: stepName = "profile3.Relations2d.AddKeypoint"
2540: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2541: stepName = "profile3.Relations2d.AddKeypoint"
2542: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2543: stepName = "profile3.Relations2d.AddKeypoint"
2544: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2545: stepName = "profile3.Relations2d.AddFix"
2546: profile3.Relations2d.AddFix(line4)
2547: stepName = "profile3.Relations2d.AddFix"
2548: profile3.Relations2d.AddFix(line6)
2549: stepName = "profile3.Dimensions.Constraint"
2550: profile3.Dimensions.Constraint = False
2551: stepName = "profile3.Dimensions.AddLength"
2552: dimension8 = profile3.Dimensions.AddLength(line4)
2553: stepName = "profile3.Dimensions.AddLength"
2554: dimension9 = profile3.Dimensions.AddLength(line5)
2555: stepName = "profile3.End"
2556: validation10 = profile3.[End](12)
2557: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2558: stepName = "profile3.Visible"
2559: profile3.Visible = False
2560: stepName = "profile3.Lines2d.AddBy2Points"
2561: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
2562: stepName = "profile3.SetAxisOfRevolution"
2563: axis12 = profile3.SetAxisOfRevolution(axisline11)
2564: stepName = "helpers.BodyVolume"
2565: volume13 = BodyVolume(doc)
2566: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
2567: array3 = TypedArray("Profile", New Object() {profile3})
2568: model = doc.Models.AddFiniteRevolvedProtrusion(1, array3, axis12, 2, 6.283185307179586)
2569: stepName = "helpers.CheckFeature"
2570: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
2571: stepName = "model.RevolvedProtrusions.Item"
2572: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P02b"
2574: stepName = "helpers.BasePlane"
2575: plane1 = BasePlane(doc, "XZ")
2576: stepName = "doc.ProfileSets.Add"
2577: ps2 = doc.ProfileSets.Add()
2578: stepName = "ps2.Profiles.Add"
2579: profile3 = ps2.Profiles.Add(plane1)
2580: stepName = "profile3.Lines2d.AddBy2Points"
2581: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
2582: stepName = "profile3.Lines2d.AddBy2Points"
2583: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
2584: stepName = "profile3.Lines2d.AddBy2Points"
2585: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
2586: stepName = "profile3.Lines2d.AddBy2Points"
2587: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
2588: stepName = "profile3.Relations2d.AddKeypoint"
2589: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2590: stepName = "profile3.Relations2d.AddKeypoint"
2591: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2592: stepName = "profile3.Relations2d.AddKeypoint"
2593: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2594: stepName = "profile3.Relations2d.AddKeypoint"
2595: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2596: stepName = "profile3.Relations2d.AddFix"
2597: profile3.Relations2d.AddFix(line4)
2598: stepName = "profile3.Relations2d.AddFix"
2599: profile3.Relations2d.AddFix(line6)
2600: stepName = "profile3.Dimensions.Constraint"
2601: profile3.Dimensions.Constraint = False
2602: stepName = "profile3.Dimensions.AddLength"
2603: dimension8 = profile3.Dimensions.AddLength(line4)
2604: stepName = "profile3.Dimensions.AddLength"
2605: dimension9 = profile3.Dimensions.AddLength(line5)
2606: stepName = "profile3.End"
2607: validation10 = profile3.[End](12)
2608: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2609: stepName = "profile3.Visible"
2610: profile3.Visible = False
2611: stepName = "profile3.Lines2d.AddBy2Points"
2612: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
2613: stepName = "profile3.SetAxisOfRevolution"
2614: axis12 = profile3.SetAxisOfRevolution(axisline11)
2615: stepName = "helpers.BodyVolume"
2616: volume13 = BodyVolume(doc)
2617: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
2618: array4 = TypedArray("Profile", New Object() {profile3})
2619: model = doc.Models.AddFiniteRevolvedProtrusion(1, array4, axis12, 2, 4.71238898038469)
2620: stepName = "helpers.CheckFeature"
2621: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
2622: stepName = "model.RevolvedProtrusions.Item"
2623: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P03a"
2625: stepName = "helpers.BasePlane"
2626: plane1 = BasePlane(doc, "XY")
2627: stepName = "doc.ProfileSets.Add"
2628: ps2 = doc.ProfileSets.Add()
2629: stepName = "ps2.Profiles.Add"
2630: profile3 = ps2.Profiles.Add(plane1)
2631: stepName = "profile3.Lines2d.AddBy2Points"
2632: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2633: stepName = "profile3.Lines2d.AddBy2Points"
2634: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2635: stepName = "profile3.Lines2d.AddBy2Points"
2636: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2637: stepName = "profile3.Lines2d.AddBy2Points"
2638: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2639: stepName = "profile3.Relations2d.AddKeypoint"
2640: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2641: stepName = "profile3.Relations2d.AddKeypoint"
2642: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2643: stepName = "profile3.Relations2d.AddKeypoint"
2644: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2645: stepName = "profile3.Relations2d.AddKeypoint"
2646: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2647: stepName = "profile3.Relations2d.AddFix"
2648: profile3.Relations2d.AddFix(line4)
2649: stepName = "profile3.Relations2d.AddFix"
2650: profile3.Relations2d.AddFix(line6)
2651: stepName = "profile3.Dimensions.Constraint"
2652: profile3.Dimensions.Constraint = False
2653: stepName = "profile3.Dimensions.AddLength"
2654: dimension8 = profile3.Dimensions.AddLength(line4)
2655: stepName = "profile3.Dimensions.AddLength"
2656: dimension9 = profile3.Dimensions.AddLength(line5)
2657: stepName = "profile3.End"
2658: validation10 = profile3.[End](12)
2659: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2660: stepName = "profile3.Visible"
2661: profile3.Visible = False
2662: stepName = "helpers.BodyVolume"
2663: volume11 = BodyVolume(doc)
2664: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2665: array5 = TypedArray("Profile", New Object() {profile3})
2666: model = doc.Models.AddFiniteExtrudedProtrusion(1, array5, PlaneSide(plane1, 2, 2), 0.01)
2667: stepName = "helpers.CheckFeature"
2668: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2669: stepName = "model.ExtrudedProtrusions.Item"
2670: feature12 = model.ExtrudedProtrusions.Item(1)
2671: stepName = "helpers.FaceAt"
2672: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
2673: stepName = "doc.RefPlanes.AddParallelByDistance"
2674: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2675: stepName = "doc.ProfileSets.Add"
2676: ps15 = doc.ProfileSets.Add()
2677: stepName = "ps15.Profiles.Add"
2678: profile16 = ps15.Profiles.Add(plane14)
2679: stepName = "profile16.Holes2d.Add"
2680: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
2681: stepName = "profile16.End"
2682: validation18 = profile16.[End](1)
2683: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
2684: stepName = "profile16.Visible"
2685: profile16.Visible = False
2686: stepName = "doc.HoleDataCollection.Add"
2687: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
2688: stepName = "helpers.BodyVolume"
2689: volume21 = BodyVolume(doc)
2690: stepName = "model.Holes.AddThroughAll"
2691: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
2692: stepName = "helpers.CheckFeature"
2693: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P03b"
2695: stepName = "helpers.BasePlane"
2696: plane1 = BasePlane(doc, "XY")
2697: stepName = "doc.ProfileSets.Add"
2698: ps2 = doc.ProfileSets.Add()
2699: stepName = "ps2.Profiles.Add"
2700: profile3 = ps2.Profiles.Add(plane1)
2701: stepName = "profile3.Lines2d.AddBy2Points"
2702: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2703: stepName = "profile3.Lines2d.AddBy2Points"
2704: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2705: stepName = "profile3.Lines2d.AddBy2Points"
2706: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2707: stepName = "profile3.Lines2d.AddBy2Points"
2708: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2709: stepName = "profile3.Relations2d.AddKeypoint"
2710: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2711: stepName = "profile3.Relations2d.AddKeypoint"
2712: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2713: stepName = "profile3.Relations2d.AddKeypoint"
2714: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2715: stepName = "profile3.Relations2d.AddKeypoint"
2716: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2717: stepName = "profile3.Relations2d.AddFix"
2718: profile3.Relations2d.AddFix(line4)
2719: stepName = "profile3.Relations2d.AddFix"
2720: profile3.Relations2d.AddFix(line6)
2721: stepName = "profile3.Dimensions.Constraint"
2722: profile3.Dimensions.Constraint = False
2723: stepName = "profile3.Dimensions.AddLength"
2724: dimension8 = profile3.Dimensions.AddLength(line4)
2725: stepName = "profile3.Dimensions.AddLength"
2726: dimension9 = profile3.Dimensions.AddLength(line5)
2727: stepName = "profile3.End"
2728: validation10 = profile3.[End](12)
2729: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2730: stepName = "profile3.Visible"
2731: profile3.Visible = False
2732: stepName = "helpers.BodyVolume"
2733: volume11 = BodyVolume(doc)
2734: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2735: array6 = TypedArray("Profile", New Object() {profile3})
2736: model = doc.Models.AddFiniteExtrudedProtrusion(1, array6, PlaneSide(plane1, 2, 2), 0.01)
2737: stepName = "helpers.CheckFeature"
2738: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2739: stepName = "model.ExtrudedProtrusions.Item"
2740: feature12 = model.ExtrudedProtrusions.Item(1)
2741: stepName = "helpers.FaceAt"
2742: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
2743: stepName = "doc.RefPlanes.AddParallelByDistance"
2744: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2745: stepName = "doc.ProfileSets.Add"
2746: ps15 = doc.ProfileSets.Add()
2747: stepName = "ps15.Profiles.Add"
2748: profile16 = ps15.Profiles.Add(plane14)
2749: stepName = "profile16.Holes2d.Add"
2750: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
2751: stepName = "profile16.End"
2752: validation18 = profile16.[End](1)
2753: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
2754: stepName = "profile16.Visible"
2755: profile16.Visible = False
2756: stepName = "doc.HoleDataCollection.Add"
2757: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igCounterboreHole"), 0.005, 0.009, 0.003, 0.0, 0.0, 0)
2758: stepName = "helpers.BodyVolume"
2759: volume21 = BodyVolume(doc)
2760: stepName = "model.Holes.AddThroughAll"
2761: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
2762: stepName = "helpers.CheckFeature"
2763: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P04a"
2765: stepName = "helpers.BasePlane"
2766: plane1 = BasePlane(doc, "XY")
2767: stepName = "doc.ProfileSets.Add"
2768: ps2 = doc.ProfileSets.Add()
2769: stepName = "ps2.Profiles.Add"
2770: profile3 = ps2.Profiles.Add(plane1)
2771: stepName = "profile3.Lines2d.AddBy2Points"
2772: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2773: stepName = "profile3.Lines2d.AddBy2Points"
2774: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2775: stepName = "profile3.Lines2d.AddBy2Points"
2776: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2777: stepName = "profile3.Lines2d.AddBy2Points"
2778: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2779: stepName = "profile3.Relations2d.AddKeypoint"
2780: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2781: stepName = "profile3.Relations2d.AddKeypoint"
2782: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2783: stepName = "profile3.Relations2d.AddKeypoint"
2784: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2785: stepName = "profile3.Relations2d.AddKeypoint"
2786: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2787: stepName = "profile3.Relations2d.AddFix"
2788: profile3.Relations2d.AddFix(line4)
2789: stepName = "profile3.Relations2d.AddFix"
2790: profile3.Relations2d.AddFix(line6)
2791: stepName = "profile3.Dimensions.Constraint"
2792: profile3.Dimensions.Constraint = False
2793: stepName = "profile3.Dimensions.AddLength"
2794: dimension8 = profile3.Dimensions.AddLength(line4)
2795: stepName = "profile3.Dimensions.AddLength"
2796: dimension9 = profile3.Dimensions.AddLength(line5)
2797: stepName = "profile3.End"
2798: validation10 = profile3.[End](12)
2799: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2800: stepName = "profile3.Visible"
2801: profile3.Visible = False
2802: stepName = "helpers.BodyVolume"
2803: volume11 = BodyVolume(doc)
2804: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2805: array7 = TypedArray("Profile", New Object() {profile3})
2806: model = doc.Models.AddFiniteExtrudedProtrusion(1, array7, PlaneSide(plane1, 2, 2), 0.01)
2807: stepName = "helpers.CheckFeature"
2808: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2809: stepName = "model.ExtrudedProtrusions.Item"
2810: feature12 = model.ExtrudedProtrusions.Item(1)
2811: stepName = "helpers.EdgeAt"
2812: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
2813: stepName = "helpers.BodyVolume"
2814: volume15 = BodyVolume(doc)
2815: stepName = "model.Rounds.Add"
2816: array8 = TypedArray("Edge", New Object() {edge13})
2817: array9 = TypedArray("Double", New Object() {0.002})
2818: round14 = model.Rounds.Add(1, array8, array9)
2819: stepName = "helpers.CheckFeature"
2820: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04b"
2822: stepName = "helpers.BasePlane"
2823: plane1 = BasePlane(doc, "XY")
2824: stepName = "doc.ProfileSets.Add"
2825: ps2 = doc.ProfileSets.Add()
2826: stepName = "ps2.Profiles.Add"
2827: profile3 = ps2.Profiles.Add(plane1)
2828: stepName = "profile3.Lines2d.AddBy2Points"
2829: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2830: stepName = "profile3.Lines2d.AddBy2Points"
2831: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2832: stepName = "profile3.Lines2d.AddBy2Points"
2833: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2834: stepName = "profile3.Lines2d.AddBy2Points"
2835: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2836: stepName = "profile3.Relations2d.AddKeypoint"
2837: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2838: stepName = "profile3.Relations2d.AddKeypoint"
2839: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2840: stepName = "profile3.Relations2d.AddKeypoint"
2841: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2842: stepName = "profile3.Relations2d.AddKeypoint"
2843: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2844: stepName = "profile3.Relations2d.AddFix"
2845: profile3.Relations2d.AddFix(line4)
2846: stepName = "profile3.Relations2d.AddFix"
2847: profile3.Relations2d.AddFix(line6)
2848: stepName = "profile3.Dimensions.Constraint"
2849: profile3.Dimensions.Constraint = False
2850: stepName = "profile3.Dimensions.AddLength"
2851: dimension8 = profile3.Dimensions.AddLength(line4)
2852: stepName = "profile3.Dimensions.AddLength"
2853: dimension9 = profile3.Dimensions.AddLength(line5)
2854: stepName = "profile3.End"
2855: validation10 = profile3.[End](12)
2856: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2857: stepName = "profile3.Visible"
2858: profile3.Visible = False
2859: stepName = "helpers.BodyVolume"
2860: volume11 = BodyVolume(doc)
2861: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2862: array10 = TypedArray("Profile", New Object() {profile3})
2863: model = doc.Models.AddFiniteExtrudedProtrusion(1, array10, PlaneSide(plane1, 2, 2), 0.01)
2864: stepName = "helpers.CheckFeature"
2865: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2866: stepName = "model.ExtrudedProtrusions.Item"
2867: feature12 = model.ExtrudedProtrusions.Item(1)
2868: stepName = "helpers.EdgeAt"
2869: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
2870: stepName = "helpers.BodyVolume"
2871: volume15 = BodyVolume(doc)
2872: stepName = "model.Rounds.Add"
2873: array11 = TypedArray("Edge", New Object() {edge13})
2874: array12 = TypedArray("Double", New Object() {0.003})
2875: round14 = model.Rounds.Add(1, array11, array12)
2876: stepName = "helpers.CheckFeature"
2877: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04c"
2879: stepName = "helpers.BasePlane"
2880: plane1 = BasePlane(doc, "XY")
2881: stepName = "doc.ProfileSets.Add"
2882: ps2 = doc.ProfileSets.Add()
2883: stepName = "ps2.Profiles.Add"
2884: profile3 = ps2.Profiles.Add(plane1)
2885: stepName = "profile3.Lines2d.AddBy2Points"
2886: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2887: stepName = "profile3.Lines2d.AddBy2Points"
2888: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2889: stepName = "profile3.Lines2d.AddBy2Points"
2890: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2891: stepName = "profile3.Lines2d.AddBy2Points"
2892: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2893: stepName = "profile3.Relations2d.AddKeypoint"
2894: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2895: stepName = "profile3.Relations2d.AddKeypoint"
2896: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2897: stepName = "profile3.Relations2d.AddKeypoint"
2898: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2899: stepName = "profile3.Relations2d.AddKeypoint"
2900: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2901: stepName = "profile3.Relations2d.AddFix"
2902: profile3.Relations2d.AddFix(line4)
2903: stepName = "profile3.Relations2d.AddFix"
2904: profile3.Relations2d.AddFix(line6)
2905: stepName = "profile3.Dimensions.Constraint"
2906: profile3.Dimensions.Constraint = False
2907: stepName = "profile3.Dimensions.AddLength"
2908: dimension8 = profile3.Dimensions.AddLength(line4)
2909: stepName = "profile3.Dimensions.AddLength"
2910: dimension9 = profile3.Dimensions.AddLength(line5)
2911: stepName = "profile3.End"
2912: validation10 = profile3.[End](12)
2913: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2914: stepName = "profile3.Visible"
2915: profile3.Visible = False
2916: stepName = "helpers.BodyVolume"
2917: volume11 = BodyVolume(doc)
2918: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2919: array13 = TypedArray("Profile", New Object() {profile3})
2920: model = doc.Models.AddFiniteExtrudedProtrusion(1, array13, PlaneSide(plane1, 2, 2), 0.01)
2921: stepName = "helpers.CheckFeature"
2922: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2923: stepName = "model.ExtrudedProtrusions.Item"
2924: feature12 = model.ExtrudedProtrusions.Item(1)
2925: stepName = "helpers.EdgeAt"
2926: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
2927: stepName = "helpers.EdgeAt"
2928: edge14 = EdgeAt(model, -0.01, 0.015, 0.005, 2)
2929: stepName = "helpers.BodyVolume"
2930: volume16 = BodyVolume(doc)
2931: stepName = "model.Rounds.Add"
2932: array14 = TypedArray("Edge", New Object() {edge13, edge14})
2933: array15 = TypedArray("Double", New Object() {0.002, 0.002})
2934: round15 = model.Rounds.Add(2, array14, array15)
2935: stepName = "helpers.CheckFeature"
2936: CheckFeature(doc, round15, volume16, "change", "model.Rounds.Add", False)
            Case "P04d"
2938: stepName = "helpers.BasePlane"
2939: plane1 = BasePlane(doc, "XY")
2940: stepName = "doc.ProfileSets.Add"
2941: ps2 = doc.ProfileSets.Add()
2942: stepName = "ps2.Profiles.Add"
2943: profile3 = ps2.Profiles.Add(plane1)
2944: stepName = "profile3.Lines2d.AddBy2Points"
2945: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2946: stepName = "profile3.Lines2d.AddBy2Points"
2947: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2948: stepName = "profile3.Lines2d.AddBy2Points"
2949: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2950: stepName = "profile3.Lines2d.AddBy2Points"
2951: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2952: stepName = "profile3.Relations2d.AddKeypoint"
2953: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2954: stepName = "profile3.Relations2d.AddKeypoint"
2955: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2956: stepName = "profile3.Relations2d.AddKeypoint"
2957: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2958: stepName = "profile3.Relations2d.AddKeypoint"
2959: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2960: stepName = "profile3.Relations2d.AddFix"
2961: profile3.Relations2d.AddFix(line4)
2962: stepName = "profile3.Relations2d.AddFix"
2963: profile3.Relations2d.AddFix(line6)
2964: stepName = "profile3.Dimensions.Constraint"
2965: profile3.Dimensions.Constraint = False
2966: stepName = "profile3.Dimensions.AddLength"
2967: dimension8 = profile3.Dimensions.AddLength(line4)
2968: stepName = "profile3.Dimensions.AddLength"
2969: dimension9 = profile3.Dimensions.AddLength(line5)
2970: stepName = "profile3.End"
2971: validation10 = profile3.[End](12)
2972: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2973: stepName = "profile3.Visible"
2974: profile3.Visible = False
2975: stepName = "helpers.BodyVolume"
2976: volume11 = BodyVolume(doc)
2977: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2978: array16 = TypedArray("Profile", New Object() {profile3})
2979: model = doc.Models.AddFiniteExtrudedProtrusion(1, array16, PlaneSide(plane1, 2, 2), 0.01)
2980: stepName = "helpers.CheckFeature"
2981: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2982: stepName = "model.ExtrudedProtrusions.Item"
2983: feature12 = model.ExtrudedProtrusions.Item(1)
2984: stepName = "helpers.EdgeAt"
2985: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
2986: stepName = "helpers.VertexAt"
2987: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
2988: stepName = "helpers.VertexAt"
2989: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
2990: stepName = "helpers.BodyVolume"
2991: volume17 = BodyVolume(doc)
2992: stepName = "model.Rounds.AddVariable"
2993: array17 = TypedArray("Edge", New Object() {edge13})
2994: array18 = TypedArray("Vertex", New Object() {vertex14, vertex15})
2995: array19 = TypedArray("Double", New Object() {0.001, 0.003})
2996: round16 = model.Rounds.AddVariable(1, array17, 2, array18, array19)
2997: stepName = "helpers.CheckFeature"
2998: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P04e"
3000: stepName = "helpers.BasePlane"
3001: plane1 = BasePlane(doc, "XY")
3002: stepName = "doc.ProfileSets.Add"
3003: ps2 = doc.ProfileSets.Add()
3004: stepName = "ps2.Profiles.Add"
3005: profile3 = ps2.Profiles.Add(plane1)
3006: stepName = "profile3.Lines2d.AddBy2Points"
3007: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3008: stepName = "profile3.Lines2d.AddBy2Points"
3009: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3010: stepName = "profile3.Lines2d.AddBy2Points"
3011: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3012: stepName = "profile3.Lines2d.AddBy2Points"
3013: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3014: stepName = "profile3.Relations2d.AddKeypoint"
3015: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3016: stepName = "profile3.Relations2d.AddKeypoint"
3017: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3018: stepName = "profile3.Relations2d.AddKeypoint"
3019: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3020: stepName = "profile3.Relations2d.AddKeypoint"
3021: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3022: stepName = "profile3.Relations2d.AddFix"
3023: profile3.Relations2d.AddFix(line4)
3024: stepName = "profile3.Relations2d.AddFix"
3025: profile3.Relations2d.AddFix(line6)
3026: stepName = "profile3.Dimensions.Constraint"
3027: profile3.Dimensions.Constraint = False
3028: stepName = "profile3.Dimensions.AddLength"
3029: dimension8 = profile3.Dimensions.AddLength(line4)
3030: stepName = "profile3.Dimensions.AddLength"
3031: dimension9 = profile3.Dimensions.AddLength(line5)
3032: stepName = "profile3.End"
3033: validation10 = profile3.[End](12)
3034: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3035: stepName = "profile3.Visible"
3036: profile3.Visible = False
3037: stepName = "helpers.BodyVolume"
3038: volume11 = BodyVolume(doc)
3039: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3040: array20 = TypedArray("Profile", New Object() {profile3})
3041: model = doc.Models.AddFiniteExtrudedProtrusion(1, array20, PlaneSide(plane1, 2, 2), 0.01)
3042: stepName = "helpers.CheckFeature"
3043: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3044: stepName = "model.ExtrudedProtrusions.Item"
3045: feature12 = model.ExtrudedProtrusions.Item(1)
3046: stepName = "helpers.EdgeAt"
3047: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3048: stepName = "helpers.VertexAt"
3049: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
3050: stepName = "helpers.VertexAt"
3051: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
3052: stepName = "helpers.BodyVolume"
3053: volume17 = BodyVolume(doc)
3054: stepName = "model.Rounds.AddVariable"
3055: array21 = TypedArray("Edge", New Object() {edge13})
3056: array22 = TypedArray("Vertex", New Object() {vertex14, vertex15})
3057: array23 = TypedArray("Double", New Object() {0.003, 0.001})
3058: round16 = model.Rounds.AddVariable(1, array21, 2, array22, array23)
3059: stepName = "helpers.CheckFeature"
3060: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P05a"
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
3102: array24 = TypedArray("Profile", New Object() {profile3})
3103: model = doc.Models.AddFiniteExtrudedProtrusion(1, array24, PlaneSide(plane1, 2, 2), 0.01)
3104: stepName = "helpers.CheckFeature"
3105: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3106: stepName = "model.ExtrudedProtrusions.Item"
3107: feature12 = model.ExtrudedProtrusions.Item(1)
3108: stepName = "helpers.EdgeAt"
3109: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
3110: stepName = "helpers.BodyVolume"
3111: volume15 = BodyVolume(doc)
3112: stepName = "model.Chamfers.AddEqualSetback"
3113: array25 = TypedArray("Edge", New Object() {edge13})
3114: chamfer14 = model.Chamfers.AddEqualSetback(1, array25, 0.001)
3115: stepName = "helpers.CheckFeature"
3116: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05b"
3118: stepName = "helpers.BasePlane"
3119: plane1 = BasePlane(doc, "XY")
3120: stepName = "doc.ProfileSets.Add"
3121: ps2 = doc.ProfileSets.Add()
3122: stepName = "ps2.Profiles.Add"
3123: profile3 = ps2.Profiles.Add(plane1)
3124: stepName = "profile3.Lines2d.AddBy2Points"
3125: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3126: stepName = "profile3.Lines2d.AddBy2Points"
3127: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3128: stepName = "profile3.Lines2d.AddBy2Points"
3129: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3130: stepName = "profile3.Lines2d.AddBy2Points"
3131: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3132: stepName = "profile3.Relations2d.AddKeypoint"
3133: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3134: stepName = "profile3.Relations2d.AddKeypoint"
3135: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3136: stepName = "profile3.Relations2d.AddKeypoint"
3137: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3138: stepName = "profile3.Relations2d.AddKeypoint"
3139: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3140: stepName = "profile3.Relations2d.AddFix"
3141: profile3.Relations2d.AddFix(line4)
3142: stepName = "profile3.Relations2d.AddFix"
3143: profile3.Relations2d.AddFix(line6)
3144: stepName = "profile3.Dimensions.Constraint"
3145: profile3.Dimensions.Constraint = False
3146: stepName = "profile3.Dimensions.AddLength"
3147: dimension8 = profile3.Dimensions.AddLength(line4)
3148: stepName = "profile3.Dimensions.AddLength"
3149: dimension9 = profile3.Dimensions.AddLength(line5)
3150: stepName = "profile3.End"
3151: validation10 = profile3.[End](12)
3152: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3153: stepName = "profile3.Visible"
3154: profile3.Visible = False
3155: stepName = "helpers.BodyVolume"
3156: volume11 = BodyVolume(doc)
3157: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3158: array26 = TypedArray("Profile", New Object() {profile3})
3159: model = doc.Models.AddFiniteExtrudedProtrusion(1, array26, PlaneSide(plane1, 2, 2), 0.01)
3160: stepName = "helpers.CheckFeature"
3161: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3162: stepName = "model.ExtrudedProtrusions.Item"
3163: feature12 = model.ExtrudedProtrusions.Item(1)
3164: stepName = "helpers.EdgeAt"
3165: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
3166: stepName = "helpers.BodyVolume"
3167: volume15 = BodyVolume(doc)
3168: stepName = "model.Chamfers.AddEqualSetback"
3169: array27 = TypedArray("Edge", New Object() {edge13})
3170: chamfer14 = model.Chamfers.AddEqualSetback(1, array27, 0.0015)
3171: stepName = "helpers.CheckFeature"
3172: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05c"
3174: stepName = "helpers.BasePlane"
3175: plane1 = BasePlane(doc, "XY")
3176: stepName = "doc.ProfileSets.Add"
3177: ps2 = doc.ProfileSets.Add()
3178: stepName = "ps2.Profiles.Add"
3179: profile3 = ps2.Profiles.Add(plane1)
3180: stepName = "profile3.Lines2d.AddBy2Points"
3181: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3182: stepName = "profile3.Lines2d.AddBy2Points"
3183: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3184: stepName = "profile3.Lines2d.AddBy2Points"
3185: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3186: stepName = "profile3.Lines2d.AddBy2Points"
3187: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3188: stepName = "profile3.Relations2d.AddKeypoint"
3189: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3190: stepName = "profile3.Relations2d.AddKeypoint"
3191: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3192: stepName = "profile3.Relations2d.AddKeypoint"
3193: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3194: stepName = "profile3.Relations2d.AddKeypoint"
3195: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3196: stepName = "profile3.Relations2d.AddFix"
3197: profile3.Relations2d.AddFix(line4)
3198: stepName = "profile3.Relations2d.AddFix"
3199: profile3.Relations2d.AddFix(line6)
3200: stepName = "profile3.Dimensions.Constraint"
3201: profile3.Dimensions.Constraint = False
3202: stepName = "profile3.Dimensions.AddLength"
3203: dimension8 = profile3.Dimensions.AddLength(line4)
3204: stepName = "profile3.Dimensions.AddLength"
3205: dimension9 = profile3.Dimensions.AddLength(line5)
3206: stepName = "profile3.End"
3207: validation10 = profile3.[End](12)
3208: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3209: stepName = "profile3.Visible"
3210: profile3.Visible = False
3211: stepName = "helpers.BodyVolume"
3212: volume11 = BodyVolume(doc)
3213: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3214: array28 = TypedArray("Profile", New Object() {profile3})
3215: model = doc.Models.AddFiniteExtrudedProtrusion(1, array28, PlaneSide(plane1, 2, 2), 0.01)
3216: stepName = "helpers.CheckFeature"
3217: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3218: stepName = "model.ExtrudedProtrusions.Item"
3219: feature12 = model.ExtrudedProtrusions.Item(1)
3220: stepName = "helpers.EdgeAt"
3221: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
3222: stepName = "helpers.ChamferFace"
3223: face14 = ChamferFace(model, edge13, False)
3224: stepName = "helpers.BodyVolume"
3225: volume16 = BodyVolume(doc)
3226: stepName = "model.Chamfers.AddUnequalSetback"
3227: array29 = TypedArray("Edge", New Object() {edge13})
3228: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array29, 0.001, 0.002)
3229: stepName = "helpers.CheckFeature"
3230: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05d"
3232: stepName = "helpers.BasePlane"
3233: plane1 = BasePlane(doc, "XY")
3234: stepName = "doc.ProfileSets.Add"
3235: ps2 = doc.ProfileSets.Add()
3236: stepName = "ps2.Profiles.Add"
3237: profile3 = ps2.Profiles.Add(plane1)
3238: stepName = "profile3.Lines2d.AddBy2Points"
3239: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3240: stepName = "profile3.Lines2d.AddBy2Points"
3241: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3242: stepName = "profile3.Lines2d.AddBy2Points"
3243: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3244: stepName = "profile3.Lines2d.AddBy2Points"
3245: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3246: stepName = "profile3.Relations2d.AddKeypoint"
3247: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3248: stepName = "profile3.Relations2d.AddKeypoint"
3249: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3250: stepName = "profile3.Relations2d.AddKeypoint"
3251: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3252: stepName = "profile3.Relations2d.AddKeypoint"
3253: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3254: stepName = "profile3.Relations2d.AddFix"
3255: profile3.Relations2d.AddFix(line4)
3256: stepName = "profile3.Relations2d.AddFix"
3257: profile3.Relations2d.AddFix(line6)
3258: stepName = "profile3.Dimensions.Constraint"
3259: profile3.Dimensions.Constraint = False
3260: stepName = "profile3.Dimensions.AddLength"
3261: dimension8 = profile3.Dimensions.AddLength(line4)
3262: stepName = "profile3.Dimensions.AddLength"
3263: dimension9 = profile3.Dimensions.AddLength(line5)
3264: stepName = "profile3.End"
3265: validation10 = profile3.[End](12)
3266: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3267: stepName = "profile3.Visible"
3268: profile3.Visible = False
3269: stepName = "helpers.BodyVolume"
3270: volume11 = BodyVolume(doc)
3271: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3272: array30 = TypedArray("Profile", New Object() {profile3})
3273: model = doc.Models.AddFiniteExtrudedProtrusion(1, array30, PlaneSide(plane1, 2, 2), 0.01)
3274: stepName = "helpers.CheckFeature"
3275: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3276: stepName = "model.ExtrudedProtrusions.Item"
3277: feature12 = model.ExtrudedProtrusions.Item(1)
3278: stepName = "helpers.EdgeAt"
3279: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
3280: stepName = "helpers.ChamferFace"
3281: face14 = ChamferFace(model, edge13, True)
3282: stepName = "helpers.BodyVolume"
3283: volume16 = BodyVolume(doc)
3284: stepName = "model.Chamfers.AddUnequalSetback"
3285: array31 = TypedArray("Edge", New Object() {edge13})
3286: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array31, 0.001, 0.002)
3287: stepName = "helpers.CheckFeature"
3288: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05e"
3290: stepName = "helpers.BasePlane"
3291: plane1 = BasePlane(doc, "XY")
3292: stepName = "doc.ProfileSets.Add"
3293: ps2 = doc.ProfileSets.Add()
3294: stepName = "ps2.Profiles.Add"
3295: profile3 = ps2.Profiles.Add(plane1)
3296: stepName = "profile3.Lines2d.AddBy2Points"
3297: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3298: stepName = "profile3.Lines2d.AddBy2Points"
3299: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3300: stepName = "profile3.Lines2d.AddBy2Points"
3301: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3302: stepName = "profile3.Lines2d.AddBy2Points"
3303: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3304: stepName = "profile3.Relations2d.AddKeypoint"
3305: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3306: stepName = "profile3.Relations2d.AddKeypoint"
3307: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3308: stepName = "profile3.Relations2d.AddKeypoint"
3309: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3310: stepName = "profile3.Relations2d.AddKeypoint"
3311: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3312: stepName = "profile3.Relations2d.AddFix"
3313: profile3.Relations2d.AddFix(line4)
3314: stepName = "profile3.Relations2d.AddFix"
3315: profile3.Relations2d.AddFix(line6)
3316: stepName = "profile3.Dimensions.Constraint"
3317: profile3.Dimensions.Constraint = False
3318: stepName = "profile3.Dimensions.AddLength"
3319: dimension8 = profile3.Dimensions.AddLength(line4)
3320: stepName = "profile3.Dimensions.AddLength"
3321: dimension9 = profile3.Dimensions.AddLength(line5)
3322: stepName = "profile3.End"
3323: validation10 = profile3.[End](12)
3324: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3325: stepName = "profile3.Visible"
3326: profile3.Visible = False
3327: stepName = "helpers.BodyVolume"
3328: volume11 = BodyVolume(doc)
3329: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3330: array32 = TypedArray("Profile", New Object() {profile3})
3331: model = doc.Models.AddFiniteExtrudedProtrusion(1, array32, PlaneSide(plane1, 2, 2), 0.01)
3332: stepName = "helpers.CheckFeature"
3333: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3334: stepName = "model.ExtrudedProtrusions.Item"
3335: feature12 = model.ExtrudedProtrusions.Item(1)
3336: stepName = "helpers.EdgeAt"
3337: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
3338: stepName = "helpers.FaceAt"
3339: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
3340: stepName = "helpers.BodyVolume"
3341: volume16 = BodyVolume(doc)
3342: stepName = "model.Chamfers.AddSetbackAngle"
3343: array33 = TypedArray("Edge", New Object() {edge13})
3344: chamfer15 = model.Chamfers.AddSetbackAngle(face14, 1, array33, 0.002, 0.5235987755982988)
3345: stepName = "helpers.CheckFeature"
3346: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P05f"
3348: stepName = "helpers.BasePlane"
3349: plane1 = BasePlane(doc, "XY")
3350: stepName = "doc.ProfileSets.Add"
3351: ps2 = doc.ProfileSets.Add()
3352: stepName = "ps2.Profiles.Add"
3353: profile3 = ps2.Profiles.Add(plane1)
3354: stepName = "profile3.Lines2d.AddBy2Points"
3355: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3356: stepName = "profile3.Lines2d.AddBy2Points"
3357: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3358: stepName = "profile3.Lines2d.AddBy2Points"
3359: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3360: stepName = "profile3.Lines2d.AddBy2Points"
3361: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3362: stepName = "profile3.Relations2d.AddKeypoint"
3363: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3364: stepName = "profile3.Relations2d.AddKeypoint"
3365: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3366: stepName = "profile3.Relations2d.AddKeypoint"
3367: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3368: stepName = "profile3.Relations2d.AddKeypoint"
3369: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3370: stepName = "profile3.Relations2d.AddFix"
3371: profile3.Relations2d.AddFix(line4)
3372: stepName = "profile3.Relations2d.AddFix"
3373: profile3.Relations2d.AddFix(line6)
3374: stepName = "profile3.Dimensions.Constraint"
3375: profile3.Dimensions.Constraint = False
3376: stepName = "profile3.Dimensions.AddLength"
3377: dimension8 = profile3.Dimensions.AddLength(line4)
3378: stepName = "profile3.Dimensions.AddLength"
3379: dimension9 = profile3.Dimensions.AddLength(line5)
3380: stepName = "profile3.End"
3381: validation10 = profile3.[End](12)
3382: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3383: stepName = "profile3.Visible"
3384: profile3.Visible = False
3385: stepName = "helpers.BodyVolume"
3386: volume11 = BodyVolume(doc)
3387: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3388: array34 = TypedArray("Profile", New Object() {profile3})
3389: model = doc.Models.AddFiniteExtrudedProtrusion(1, array34, PlaneSide(plane1, 2, 2), 0.01)
3390: stepName = "helpers.CheckFeature"
3391: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3392: stepName = "model.ExtrudedProtrusions.Item"
3393: feature12 = model.ExtrudedProtrusions.Item(1)
3394: stepName = "helpers.EdgeAt"
3395: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
3396: stepName = "helpers.FaceAt"
3397: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
3398: stepName = "helpers.OtherFace"
3399: face15 = OtherFace(model, edge13, face14)
3400: stepName = "helpers.BodyVolume"
3401: volume17 = BodyVolume(doc)
3402: stepName = "model.Chamfers.AddSetbackAngle"
3403: array35 = TypedArray("Edge", New Object() {edge13})
3404: chamfer16 = model.Chamfers.AddSetbackAngle(face15, 1, array35, 0.002, 0.5235987755982988)
3405: stepName = "helpers.CheckFeature"
3406: CheckFeature(doc, chamfer16, volume17, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P06a"
3408: stepName = "helpers.BasePlane"
3409: plane1 = BasePlane(doc, "XY")
3410: stepName = "doc.ProfileSets.Add"
3411: ps2 = doc.ProfileSets.Add()
3412: stepName = "ps2.Profiles.Add"
3413: profile3 = ps2.Profiles.Add(plane1)
3414: stepName = "profile3.Lines2d.AddBy2Points"
3415: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3416: stepName = "profile3.Lines2d.AddBy2Points"
3417: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3418: stepName = "profile3.Lines2d.AddBy2Points"
3419: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3420: stepName = "profile3.Lines2d.AddBy2Points"
3421: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3422: stepName = "profile3.Relations2d.AddKeypoint"
3423: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3424: stepName = "profile3.Relations2d.AddKeypoint"
3425: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3426: stepName = "profile3.Relations2d.AddKeypoint"
3427: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3428: stepName = "profile3.Relations2d.AddKeypoint"
3429: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3430: stepName = "profile3.Relations2d.AddFix"
3431: profile3.Relations2d.AddFix(line4)
3432: stepName = "profile3.Relations2d.AddFix"
3433: profile3.Relations2d.AddFix(line6)
3434: stepName = "profile3.Dimensions.Constraint"
3435: profile3.Dimensions.Constraint = False
3436: stepName = "profile3.Dimensions.AddLength"
3437: dimension8 = profile3.Dimensions.AddLength(line4)
3438: stepName = "profile3.Dimensions.AddLength"
3439: dimension9 = profile3.Dimensions.AddLength(line5)
3440: stepName = "profile3.End"
3441: validation10 = profile3.[End](12)
3442: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3443: stepName = "profile3.Visible"
3444: profile3.Visible = False
3445: stepName = "helpers.BodyVolume"
3446: volume11 = BodyVolume(doc)
3447: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3448: array36 = TypedArray("Profile", New Object() {profile3})
3449: model = doc.Models.AddFiniteExtrudedProtrusion(1, array36, PlaneSide(plane1, 2, 2), 0.01)
3450: stepName = "helpers.CheckFeature"
3451: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3452: stepName = "model.ExtrudedProtrusions.Item"
3453: feature12 = model.ExtrudedProtrusions.Item(1)
3454: stepName = "helpers.FaceAt"
3455: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
3456: stepName = "helpers.BodyVolume"
3457: volume15 = BodyVolume(doc)
3458: stepName = "model.Thinwalls.Add"
3459: array37 = TypedArray("Face", New Object() {face14})
3460: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.0015, array37)
3461: stepName = "helpers.CheckFeature"
3462: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P06b"
3464: stepName = "helpers.BasePlane"
3465: plane1 = BasePlane(doc, "XY")
3466: stepName = "doc.ProfileSets.Add"
3467: ps2 = doc.ProfileSets.Add()
3468: stepName = "ps2.Profiles.Add"
3469: profile3 = ps2.Profiles.Add(plane1)
3470: stepName = "profile3.Lines2d.AddBy2Points"
3471: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3472: stepName = "profile3.Lines2d.AddBy2Points"
3473: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3474: stepName = "profile3.Lines2d.AddBy2Points"
3475: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3476: stepName = "profile3.Lines2d.AddBy2Points"
3477: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3478: stepName = "profile3.Relations2d.AddKeypoint"
3479: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3480: stepName = "profile3.Relations2d.AddKeypoint"
3481: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3482: stepName = "profile3.Relations2d.AddKeypoint"
3483: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3484: stepName = "profile3.Relations2d.AddKeypoint"
3485: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3486: stepName = "profile3.Relations2d.AddFix"
3487: profile3.Relations2d.AddFix(line4)
3488: stepName = "profile3.Relations2d.AddFix"
3489: profile3.Relations2d.AddFix(line6)
3490: stepName = "profile3.Dimensions.Constraint"
3491: profile3.Dimensions.Constraint = False
3492: stepName = "profile3.Dimensions.AddLength"
3493: dimension8 = profile3.Dimensions.AddLength(line4)
3494: stepName = "profile3.Dimensions.AddLength"
3495: dimension9 = profile3.Dimensions.AddLength(line5)
3496: stepName = "profile3.End"
3497: validation10 = profile3.[End](12)
3498: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3499: stepName = "profile3.Visible"
3500: profile3.Visible = False
3501: stepName = "helpers.BodyVolume"
3502: volume11 = BodyVolume(doc)
3503: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3504: array38 = TypedArray("Profile", New Object() {profile3})
3505: model = doc.Models.AddFiniteExtrudedProtrusion(1, array38, PlaneSide(plane1, 2, 2), 0.01)
3506: stepName = "helpers.CheckFeature"
3507: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3508: stepName = "model.ExtrudedProtrusions.Item"
3509: feature12 = model.ExtrudedProtrusions.Item(1)
3510: stepName = "helpers.FaceAt"
3511: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
3512: stepName = "helpers.BodyVolume"
3513: volume15 = BodyVolume(doc)
3514: stepName = "model.Thinwalls.Add"
3515: array39 = TypedArray("Face", New Object() {face14})
3516: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.002, array39)
3517: stepName = "helpers.CheckFeature"
3518: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P07a"
3520: stepName = "helpers.BasePlane"
3521: plane1 = BasePlane(doc, "XY")
3522: stepName = "doc.ProfileSets.Add"
3523: ps2 = doc.ProfileSets.Add()
3524: stepName = "ps2.Profiles.Add"
3525: profile3 = ps2.Profiles.Add(plane1)
3526: stepName = "profile3.Lines2d.AddBy2Points"
3527: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
3528: stepName = "profile3.Lines2d.AddBy2Points"
3529: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
3530: stepName = "profile3.Lines2d.AddBy2Points"
3531: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
3532: stepName = "profile3.Lines2d.AddBy2Points"
3533: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3534: stepName = "profile3.Relations2d.AddKeypoint"
3535: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3536: stepName = "profile3.Relations2d.AddKeypoint"
3537: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3538: stepName = "profile3.Relations2d.AddKeypoint"
3539: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3540: stepName = "profile3.Relations2d.AddKeypoint"
3541: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3542: stepName = "profile3.Relations2d.AddFix"
3543: profile3.Relations2d.AddFix(line4)
3544: stepName = "profile3.Relations2d.AddFix"
3545: profile3.Relations2d.AddFix(line6)
3546: stepName = "profile3.Dimensions.Constraint"
3547: profile3.Dimensions.Constraint = False
3548: stepName = "profile3.Dimensions.AddLength"
3549: dimension8 = profile3.Dimensions.AddLength(line4)
3550: stepName = "profile3.Dimensions.AddLength"
3551: dimension9 = profile3.Dimensions.AddLength(line5)
3552: stepName = "profile3.End"
3553: validation10 = profile3.[End](12)
3554: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3555: stepName = "profile3.Visible"
3556: profile3.Visible = False
3557: stepName = "helpers.BodyVolume"
3558: volume11 = BodyVolume(doc)
3559: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3560: array40 = TypedArray("Profile", New Object() {profile3})
3561: model = doc.Models.AddFiniteExtrudedProtrusion(1, array40, PlaneSide(plane1, 2, 2), 0.005)
3562: stepName = "helpers.CheckFeature"
3563: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3564: stepName = "model.ExtrudedProtrusions.Item"
3565: feature12 = model.ExtrudedProtrusions.Item(1)
3566: stepName = "helpers.FaceAt"
3567: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
3568: stepName = "doc.RefPlanes.AddParallelByDistance"
3569: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3570: stepName = "doc.ProfileSets.Add"
3571: ps15 = doc.ProfileSets.Add()
3572: stepName = "ps15.Profiles.Add"
3573: profile16 = ps15.Profiles.Add(plane14)
3574: stepName = "profile16.Holes2d.Add"
3575: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
3576: stepName = "profile16.End"
3577: validation18 = profile16.[End](1)
3578: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
3579: stepName = "profile16.Visible"
3580: profile16.Visible = False
3581: stepName = "doc.HoleDataCollection.Add"
3582: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
3583: stepName = "helpers.BodyVolume"
3584: volume21 = BodyVolume(doc)
3585: stepName = "model.Holes.AddThroughAll"
3586: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
3587: stepName = "helpers.CheckFeature"
3588: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
3589: stepName = "helpers.BasePlane"
3590: plane22 = BasePlane(doc, "XY")
3591: stepName = "helpers.BodyVolume"
3592: volume24 = BodyVolume(doc)
3593: stepName = "model.Patterns.AddByRectangular"
3594: array41 = TypedArray("Hole", New Object() {hole20})
3595: pattern23 = model.Patterns.AddByRectangular(1, array41, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
3596: stepName = "helpers.CheckFeature"
3597: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P07b"
3599: stepName = "helpers.BasePlane"
3600: plane1 = BasePlane(doc, "XY")
3601: stepName = "doc.ProfileSets.Add"
3602: ps2 = doc.ProfileSets.Add()
3603: stepName = "ps2.Profiles.Add"
3604: profile3 = ps2.Profiles.Add(plane1)
3605: stepName = "profile3.Lines2d.AddBy2Points"
3606: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
3607: stepName = "profile3.Lines2d.AddBy2Points"
3608: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
3609: stepName = "profile3.Lines2d.AddBy2Points"
3610: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
3611: stepName = "profile3.Lines2d.AddBy2Points"
3612: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3613: stepName = "profile3.Relations2d.AddKeypoint"
3614: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3615: stepName = "profile3.Relations2d.AddKeypoint"
3616: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3617: stepName = "profile3.Relations2d.AddKeypoint"
3618: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3619: stepName = "profile3.Relations2d.AddKeypoint"
3620: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3621: stepName = "profile3.Relations2d.AddFix"
3622: profile3.Relations2d.AddFix(line4)
3623: stepName = "profile3.Relations2d.AddFix"
3624: profile3.Relations2d.AddFix(line6)
3625: stepName = "profile3.Dimensions.Constraint"
3626: profile3.Dimensions.Constraint = False
3627: stepName = "profile3.Dimensions.AddLength"
3628: dimension8 = profile3.Dimensions.AddLength(line4)
3629: stepName = "profile3.Dimensions.AddLength"
3630: dimension9 = profile3.Dimensions.AddLength(line5)
3631: stepName = "profile3.End"
3632: validation10 = profile3.[End](12)
3633: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3634: stepName = "profile3.Visible"
3635: profile3.Visible = False
3636: stepName = "helpers.BodyVolume"
3637: volume11 = BodyVolume(doc)
3638: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3639: array42 = TypedArray("Profile", New Object() {profile3})
3640: model = doc.Models.AddFiniteExtrudedProtrusion(1, array42, PlaneSide(plane1, 2, 2), 0.005)
3641: stepName = "helpers.CheckFeature"
3642: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3643: stepName = "model.ExtrudedProtrusions.Item"
3644: feature12 = model.ExtrudedProtrusions.Item(1)
3645: stepName = "helpers.FaceAt"
3646: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
3647: stepName = "doc.RefPlanes.AddParallelByDistance"
3648: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3649: stepName = "doc.ProfileSets.Add"
3650: ps15 = doc.ProfileSets.Add()
3651: stepName = "ps15.Profiles.Add"
3652: profile16 = ps15.Profiles.Add(plane14)
3653: stepName = "profile16.Holes2d.Add"
3654: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
3655: stepName = "profile16.End"
3656: validation18 = profile16.[End](1)
3657: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
3658: stepName = "profile16.Visible"
3659: profile16.Visible = False
3660: stepName = "doc.HoleDataCollection.Add"
3661: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
3662: stepName = "helpers.BodyVolume"
3663: volume21 = BodyVolume(doc)
3664: stepName = "model.Holes.AddThroughAll"
3665: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
3666: stepName = "helpers.CheckFeature"
3667: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
3668: stepName = "helpers.BasePlane"
3669: plane22 = BasePlane(doc, "XY")
3670: stepName = "helpers.BodyVolume"
3671: volume24 = BodyVolume(doc)
3672: stepName = "model.Patterns.AddByRectangular"
3673: array43 = TypedArray("Hole", New Object() {hole20})
3674: pattern23 = model.Patterns.AddByRectangular(1, array43, plane22, 4, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
3675: stepName = "helpers.CheckFeature"
3676: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P08a"
3678: stepName = "helpers.BasePlane"
3679: plane1 = BasePlane(doc, "XY")
3680: stepName = "doc.ProfileSets.Add"
3681: ps2 = doc.ProfileSets.Add()
3682: stepName = "ps2.Profiles.Add"
3683: profile3 = ps2.Profiles.Add(plane1)
3684: stepName = "profile3.Circles2d.AddByCenterRadius"
3685: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
3686: stepName = "profile3.Relations2d.AddFix"
3687: profile3.Relations2d.AddFix(circle4)
3688: stepName = "profile3.Dimensions.Constraint"
3689: profile3.Dimensions.Constraint = False
3690: stepName = "profile3.Dimensions.AddCircularDiameter"
3691: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
3692: stepName = "profile3.End"
3693: validation6 = profile3.[End](12)
3694: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
3695: stepName = "profile3.Visible"
3696: profile3.Visible = False
3697: stepName = "helpers.BodyVolume"
3698: volume7 = BodyVolume(doc)
3699: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3700: array44 = TypedArray("Profile", New Object() {profile3})
3701: model = doc.Models.AddFiniteExtrudedProtrusion(1, array44, PlaneSide(plane1, 2, 2), 0.005)
3702: stepName = "helpers.CheckFeature"
3703: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3704: stepName = "model.ExtrudedProtrusions.Item"
3705: feature8 = model.ExtrudedProtrusions.Item(1)
3706: stepName = "helpers.FaceAt"
3707: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
3708: stepName = "doc.RefPlanes.AddParallelByDistance"
3709: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3710: stepName = "doc.ProfileSets.Add"
3711: ps11 = doc.ProfileSets.Add()
3712: stepName = "ps11.Profiles.Add"
3713: profile12 = ps11.Profiles.Add(plane10)
3714: stepName = "profile12.Holes2d.Add"
3715: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
3716: stepName = "profile12.End"
3717: validation14 = profile12.[End](1)
3718: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
3719: stepName = "profile12.Visible"
3720: profile12.Visible = False
3721: stepName = "doc.HoleDataCollection.Add"
3722: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
3723: stepName = "helpers.BodyVolume"
3724: volume17 = BodyVolume(doc)
3725: stepName = "model.Holes.AddThroughAll"
3726: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
3727: stepName = "helpers.CheckFeature"
3728: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
3729: stepName = "helpers.BasePlane"
3730: plane18 = BasePlane(doc, "XY")
3731: stepName = "helpers.BodyVolume"
3732: volume20 = BodyVolume(doc)
3733: stepName = "model.Patterns.AddByCircular"
3734: array45 = TypedArray("Hole", New Object() {hole16})
3735: array46 = TypedArray("Double", New Object() {0, 0, 0})
3736: pattern19 = model.Patterns.AddByCircular(1, array45, plane18, 6, 1.0471975511965976, array46, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
3737: stepName = "helpers.CheckFeature"
3738: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P08b"
3740: stepName = "helpers.BasePlane"
3741: plane1 = BasePlane(doc, "XY")
3742: stepName = "doc.ProfileSets.Add"
3743: ps2 = doc.ProfileSets.Add()
3744: stepName = "ps2.Profiles.Add"
3745: profile3 = ps2.Profiles.Add(plane1)
3746: stepName = "profile3.Circles2d.AddByCenterRadius"
3747: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
3748: stepName = "profile3.Relations2d.AddFix"
3749: profile3.Relations2d.AddFix(circle4)
3750: stepName = "profile3.Dimensions.Constraint"
3751: profile3.Dimensions.Constraint = False
3752: stepName = "profile3.Dimensions.AddCircularDiameter"
3753: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
3754: stepName = "profile3.End"
3755: validation6 = profile3.[End](12)
3756: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
3757: stepName = "profile3.Visible"
3758: profile3.Visible = False
3759: stepName = "helpers.BodyVolume"
3760: volume7 = BodyVolume(doc)
3761: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3762: array47 = TypedArray("Profile", New Object() {profile3})
3763: model = doc.Models.AddFiniteExtrudedProtrusion(1, array47, PlaneSide(plane1, 2, 2), 0.005)
3764: stepName = "helpers.CheckFeature"
3765: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3766: stepName = "model.ExtrudedProtrusions.Item"
3767: feature8 = model.ExtrudedProtrusions.Item(1)
3768: stepName = "helpers.FaceAt"
3769: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
3770: stepName = "doc.RefPlanes.AddParallelByDistance"
3771: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3772: stepName = "doc.ProfileSets.Add"
3773: ps11 = doc.ProfileSets.Add()
3774: stepName = "ps11.Profiles.Add"
3775: profile12 = ps11.Profiles.Add(plane10)
3776: stepName = "profile12.Holes2d.Add"
3777: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
3778: stepName = "profile12.End"
3779: validation14 = profile12.[End](1)
3780: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
3781: stepName = "profile12.Visible"
3782: profile12.Visible = False
3783: stepName = "doc.HoleDataCollection.Add"
3784: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
3785: stepName = "helpers.BodyVolume"
3786: volume17 = BodyVolume(doc)
3787: stepName = "model.Holes.AddThroughAll"
3788: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
3789: stepName = "helpers.CheckFeature"
3790: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
3791: stepName = "helpers.BasePlane"
3792: plane18 = BasePlane(doc, "XY")
3793: stepName = "helpers.BodyVolume"
3794: volume20 = BodyVolume(doc)
3795: stepName = "model.Patterns.AddByCircular"
3796: array48 = TypedArray("Hole", New Object() {hole16})
3797: array49 = TypedArray("Double", New Object() {0, 0, 0})
3798: pattern19 = model.Patterns.AddByCircular(1, array48, plane18, 8, 0.7853981633974483, array49, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
3799: stepName = "helpers.CheckFeature"
3800: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P09a"
3802: stepName = "helpers.BasePlane"
3803: plane1 = BasePlane(doc, "XY")
3804: stepName = "doc.ProfileSets.Add"
3805: ps2 = doc.ProfileSets.Add()
3806: stepName = "ps2.Profiles.Add"
3807: profile3 = ps2.Profiles.Add(plane1)
3808: stepName = "profile3.Lines2d.AddBy2Points"
3809: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3810: stepName = "profile3.Lines2d.AddBy2Points"
3811: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3812: stepName = "profile3.Lines2d.AddBy2Points"
3813: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3814: stepName = "profile3.Lines2d.AddBy2Points"
3815: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3816: stepName = "profile3.Relations2d.AddKeypoint"
3817: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3818: stepName = "profile3.Relations2d.AddKeypoint"
3819: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3820: stepName = "profile3.Relations2d.AddKeypoint"
3821: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3822: stepName = "profile3.Relations2d.AddKeypoint"
3823: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3824: stepName = "profile3.Relations2d.AddFix"
3825: profile3.Relations2d.AddFix(line4)
3826: stepName = "profile3.Relations2d.AddFix"
3827: profile3.Relations2d.AddFix(line6)
3828: stepName = "profile3.Dimensions.Constraint"
3829: profile3.Dimensions.Constraint = False
3830: stepName = "profile3.Dimensions.AddLength"
3831: dimension8 = profile3.Dimensions.AddLength(line4)
3832: stepName = "profile3.Dimensions.AddLength"
3833: dimension9 = profile3.Dimensions.AddLength(line5)
3834: stepName = "profile3.End"
3835: validation10 = profile3.[End](12)
3836: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3837: stepName = "profile3.Visible"
3838: profile3.Visible = False
3839: stepName = "helpers.BodyVolume"
3840: volume11 = BodyVolume(doc)
3841: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3842: array50 = TypedArray("Profile", New Object() {profile3})
3843: model = doc.Models.AddFiniteExtrudedProtrusion(1, array50, PlaneSide(plane1, 2, 2), 0.01)
3844: stepName = "helpers.CheckFeature"
3845: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3846: stepName = "model.ExtrudedProtrusions.Item"
3847: feature12 = model.ExtrudedProtrusions.Item(1)
3848: stepName = "helpers.FaceAt"
3849: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
3850: stepName = "doc.RefPlanes.AddParallelByDistance"
3851: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3852: stepName = "doc.ProfileSets.Add"
3853: ps15 = doc.ProfileSets.Add()
3854: stepName = "ps15.Profiles.Add"
3855: profile16 = ps15.Profiles.Add(plane14)
3856: stepName = "profile16.Lines2d.AddBy2Points"
3857: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
3858: stepName = "profile16.Lines2d.AddBy2Points"
3859: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
3860: stepName = "profile16.Lines2d.AddBy2Points"
3861: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
3862: stepName = "profile16.Lines2d.AddBy2Points"
3863: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
3864: stepName = "profile16.Relations2d.AddKeypoint"
3865: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
3866: stepName = "profile16.Relations2d.AddKeypoint"
3867: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
3868: stepName = "profile16.Relations2d.AddKeypoint"
3869: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
3870: stepName = "profile16.Relations2d.AddKeypoint"
3871: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
3872: stepName = "profile16.Relations2d.AddFix"
3873: profile16.Relations2d.AddFix(line17)
3874: stepName = "profile16.Relations2d.AddFix"
3875: profile16.Relations2d.AddFix(line19)
3876: stepName = "profile16.Dimensions.Constraint"
3877: profile16.Dimensions.Constraint = False
3878: stepName = "profile16.Dimensions.AddLength"
3879: dimension21 = profile16.Dimensions.AddLength(line17)
3880: stepName = "profile16.Dimensions.AddLength"
3881: dimension22 = profile16.Dimensions.AddLength(line18)
3882: stepName = "profile16.End"
3883: validation23 = profile16.[End](1)
3884: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
3885: stepName = "profile16.Visible"
3886: profile16.Visible = False
3887: stepName = "helpers.BodyVolume"
3888: volume25 = BodyVolume(doc)
3889: stepName = "model.ExtrudedProtrusions.AddFinite"
3890: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
3891: stepName = "helpers.CheckFeature"
3892: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
3893: stepName = "helpers.BasePlane"
3894: plane26 = BasePlane(doc, "XZ")
3895: stepName = "helpers.BodyVolume"
3896: volume28 = BodyVolume(doc)
3897: stepName = "model.MirrorCopies.Add"
3898: array51 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
3899: mirror27 = model.MirrorCopies.Add(plane26, 1, array51)
3900: stepName = "helpers.CheckFeature"
3901: CheckFeature(doc, mirror27, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P09b"
3903: stepName = "helpers.BasePlane"
3904: plane1 = BasePlane(doc, "XY")
3905: stepName = "doc.ProfileSets.Add"
3906: ps2 = doc.ProfileSets.Add()
3907: stepName = "ps2.Profiles.Add"
3908: profile3 = ps2.Profiles.Add(plane1)
3909: stepName = "profile3.Lines2d.AddBy2Points"
3910: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3911: stepName = "profile3.Lines2d.AddBy2Points"
3912: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3913: stepName = "profile3.Lines2d.AddBy2Points"
3914: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3915: stepName = "profile3.Lines2d.AddBy2Points"
3916: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3917: stepName = "profile3.Relations2d.AddKeypoint"
3918: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3919: stepName = "profile3.Relations2d.AddKeypoint"
3920: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3921: stepName = "profile3.Relations2d.AddKeypoint"
3922: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3923: stepName = "profile3.Relations2d.AddKeypoint"
3924: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3925: stepName = "profile3.Relations2d.AddFix"
3926: profile3.Relations2d.AddFix(line4)
3927: stepName = "profile3.Relations2d.AddFix"
3928: profile3.Relations2d.AddFix(line6)
3929: stepName = "profile3.Dimensions.Constraint"
3930: profile3.Dimensions.Constraint = False
3931: stepName = "profile3.Dimensions.AddLength"
3932: dimension8 = profile3.Dimensions.AddLength(line4)
3933: stepName = "profile3.Dimensions.AddLength"
3934: dimension9 = profile3.Dimensions.AddLength(line5)
3935: stepName = "profile3.End"
3936: validation10 = profile3.[End](12)
3937: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3938: stepName = "profile3.Visible"
3939: profile3.Visible = False
3940: stepName = "helpers.BodyVolume"
3941: volume11 = BodyVolume(doc)
3942: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3943: array52 = TypedArray("Profile", New Object() {profile3})
3944: model = doc.Models.AddFiniteExtrudedProtrusion(1, array52, PlaneSide(plane1, 2, 2), 0.01)
3945: stepName = "helpers.CheckFeature"
3946: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3947: stepName = "model.ExtrudedProtrusions.Item"
3948: feature12 = model.ExtrudedProtrusions.Item(1)
3949: stepName = "helpers.FaceAt"
3950: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
3951: stepName = "doc.RefPlanes.AddParallelByDistance"
3952: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3953: stepName = "doc.ProfileSets.Add"
3954: ps15 = doc.ProfileSets.Add()
3955: stepName = "ps15.Profiles.Add"
3956: profile16 = ps15.Profiles.Add(plane14)
3957: stepName = "profile16.Lines2d.AddBy2Points"
3958: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1))
3959: stepName = "profile16.Lines2d.AddBy2Points"
3960: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1))
3961: stepName = "profile16.Lines2d.AddBy2Points"
3962: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1))
3963: stepName = "profile16.Lines2d.AddBy2Points"
3964: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1))
3965: stepName = "profile16.Relations2d.AddKeypoint"
3966: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
3967: stepName = "profile16.Relations2d.AddKeypoint"
3968: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
3969: stepName = "profile16.Relations2d.AddKeypoint"
3970: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
3971: stepName = "profile16.Relations2d.AddKeypoint"
3972: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
3973: stepName = "profile16.Relations2d.AddFix"
3974: profile16.Relations2d.AddFix(line17)
3975: stepName = "profile16.Relations2d.AddFix"
3976: profile16.Relations2d.AddFix(line19)
3977: stepName = "profile16.Dimensions.Constraint"
3978: profile16.Dimensions.Constraint = False
3979: stepName = "profile16.Dimensions.AddLength"
3980: dimension21 = profile16.Dimensions.AddLength(line17)
3981: stepName = "profile16.Dimensions.AddLength"
3982: dimension22 = profile16.Dimensions.AddLength(line18)
3983: stepName = "profile16.End"
3984: validation23 = profile16.[End](1)
3985: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
3986: stepName = "profile16.Visible"
3987: profile16.Visible = False
3988: stepName = "helpers.BodyVolume"
3989: volume25 = BodyVolume(doc)
3990: stepName = "model.ExtrudedProtrusions.AddFinite"
3991: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
3992: stepName = "helpers.CheckFeature"
3993: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
3994: stepName = "helpers.BasePlane"
3995: plane26 = BasePlane(doc, "XZ")
3996: stepName = "helpers.BodyVolume"
3997: volume28 = BodyVolume(doc)
3998: stepName = "model.MirrorCopies.Add"
3999: array53 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
4000: mirror27 = model.MirrorCopies.Add(plane26, 1, array53)
4001: stepName = "helpers.CheckFeature"
4002: CheckFeature(doc, mirror27, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P10a"
4004: stepName = "helpers.BasePlane"
4005: plane1 = BasePlane(doc, "XY")
4006: stepName = "doc.ProfileSets.Add"
4007: ps2 = doc.ProfileSets.Add()
4008: stepName = "ps2.Profiles.Add"
4009: profile3 = ps2.Profiles.Add(plane1)
4010: stepName = "profile3.Lines2d.AddBy2Points"
4011: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
4012: stepName = "profile3.Dimensions.Constraint"
4013: profile3.Dimensions.Constraint = False
4014: stepName = "profile3.Dimensions.AddLength"
4015: dimension5 = profile3.Dimensions.AddLength(line4)
4016: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
4017: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
4018: stepName = "profile3.Dimensions.Constraint"
4019: profile3.Dimensions.Constraint = False
4020: stepName = "profile3.Dimensions.AddCircularDiameter"
4021: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
4022: stepName = "profile3.Lines2d.AddBy2Points"
4023: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
4024: stepName = "profile3.Dimensions.Constraint"
4025: profile3.Dimensions.Constraint = False
4026: stepName = "profile3.Dimensions.AddLength"
4027: dimension9 = profile3.Dimensions.AddLength(line8)
4028: stepName = "profile3.Relations2d.AddKeypoint"
4029: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
4030: stepName = "profile3.Relations2d.AddKeypoint"
4031: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
4032: stepName = "profile3.Relations2d.AddFix"
4033: profile3.Relations2d.AddFix(line4)
4034: stepName = "profile3.End"
4035: validation10 = profile3.[End](12)
4036: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4037: stepName = "profile3.Visible"
4038: profile3.Visible = False
4039: stepName = "helpers.BasePlane"
4040: plane11 = BasePlane(doc, "YZ")
4041: stepName = "doc.ProfileSets.Add"
4042: ps12 = doc.ProfileSets.Add()
4043: stepName = "ps12.Profiles.Add"
4044: profile13 = ps12.Profiles.Add(plane11)
4045: stepName = "profile13.Circles2d.AddByCenterRadius"
4046: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.002)
4047: stepName = "profile13.Relations2d.AddFix"
4048: profile13.Relations2d.AddFix(circle14)
4049: stepName = "profile13.Dimensions.Constraint"
4050: profile13.Dimensions.Constraint = False
4051: stepName = "profile13.Dimensions.AddCircularDiameter"
4052: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
4053: stepName = "profile13.End"
4054: validation16 = profile13.[End](1)
4055: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
4056: stepName = "profile13.Visible"
4057: profile13.Visible = False
4058: stepName = "helpers.BodyVolume"
4059: volume17 = BodyVolume(doc)
4060: stepName = "doc.Models.AddSweptProtrusion"
4061: array54 = TypedArray("Profile", New Object() {profile3})
4062: array55 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
4063: array56 = TypedArray("Profile", New Object() {profile13})
4064: array57 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
4065: array58 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
4066: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array54, array55, 1, array56, array57, array58, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
4067: stepName = "helpers.CheckFeature"
4068: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
4069: stepName = "model.SweptProtrusions.Item"
4070: feature18 = model.SweptProtrusions.Item(1)
            Case "P10b"
4072: stepName = "helpers.BasePlane"
4073: plane1 = BasePlane(doc, "XY")
4074: stepName = "doc.ProfileSets.Add"
4075: ps2 = doc.ProfileSets.Add()
4076: stepName = "ps2.Profiles.Add"
4077: profile3 = ps2.Profiles.Add(plane1)
4078: stepName = "profile3.Lines2d.AddBy2Points"
4079: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
4080: stepName = "profile3.Dimensions.Constraint"
4081: profile3.Dimensions.Constraint = False
4082: stepName = "profile3.Dimensions.AddLength"
4083: dimension5 = profile3.Dimensions.AddLength(line4)
4084: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
4085: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
4086: stepName = "profile3.Dimensions.Constraint"
4087: profile3.Dimensions.Constraint = False
4088: stepName = "profile3.Dimensions.AddCircularDiameter"
4089: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
4090: stepName = "profile3.Lines2d.AddBy2Points"
4091: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
4092: stepName = "profile3.Dimensions.Constraint"
4093: profile3.Dimensions.Constraint = False
4094: stepName = "profile3.Dimensions.AddLength"
4095: dimension9 = profile3.Dimensions.AddLength(line8)
4096: stepName = "profile3.Relations2d.AddKeypoint"
4097: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
4098: stepName = "profile3.Relations2d.AddKeypoint"
4099: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
4100: stepName = "profile3.Relations2d.AddFix"
4101: profile3.Relations2d.AddFix(line4)
4102: stepName = "profile3.End"
4103: validation10 = profile3.[End](12)
4104: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4105: stepName = "profile3.Visible"
4106: profile3.Visible = False
4107: stepName = "helpers.BasePlane"
4108: plane11 = BasePlane(doc, "YZ")
4109: stepName = "doc.ProfileSets.Add"
4110: ps12 = doc.ProfileSets.Add()
4111: stepName = "ps12.Profiles.Add"
4112: profile13 = ps12.Profiles.Add(plane11)
4113: stepName = "profile13.Circles2d.AddByCenterRadius"
4114: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.0025)
4115: stepName = "profile13.Relations2d.AddFix"
4116: profile13.Relations2d.AddFix(circle14)
4117: stepName = "profile13.Dimensions.Constraint"
4118: profile13.Dimensions.Constraint = False
4119: stepName = "profile13.Dimensions.AddCircularDiameter"
4120: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
4121: stepName = "profile13.End"
4122: validation16 = profile13.[End](1)
4123: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
4124: stepName = "profile13.Visible"
4125: profile13.Visible = False
4126: stepName = "helpers.BodyVolume"
4127: volume17 = BodyVolume(doc)
4128: stepName = "doc.Models.AddSweptProtrusion"
4129: array59 = TypedArray("Profile", New Object() {profile3})
4130: array60 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
4131: array61 = TypedArray("Profile", New Object() {profile13})
4132: array62 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
4133: array63 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
4134: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array59, array60, 1, array61, array62, array63, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
4135: stepName = "helpers.CheckFeature"
4136: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
4137: stepName = "model.SweptProtrusions.Item"
4138: feature18 = model.SweptProtrusions.Item(1)
            Case "P11a"
4140: stepName = "helpers.BasePlane"
4141: plane1 = BasePlane(doc, "XY")
4142: stepName = "doc.ProfileSets.Add"
4143: ps2 = doc.ProfileSets.Add()
4144: stepName = "ps2.Profiles.Add"
4145: profile3 = ps2.Profiles.Add(plane1)
4146: stepName = "profile3.Lines2d.AddBy2Points"
4147: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
4148: stepName = "profile3.Lines2d.AddBy2Points"
4149: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
4150: stepName = "profile3.Lines2d.AddBy2Points"
4151: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
4152: stepName = "profile3.Lines2d.AddBy2Points"
4153: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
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
4173: validation10 = profile3.[End](1)
4174: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4175: stepName = "profile3.Visible"
4176: profile3.Visible = False
4177: stepName = "helpers.BasePlane"
4178: plane11 = BasePlane(doc, "XY")
4179: stepName = "doc.RefPlanes.AddParallelByDistance"
4180: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 2, 2))
4181: stepName = "doc.ProfileSets.Add"
4182: ps13 = doc.ProfileSets.Add()
4183: stepName = "ps13.Profiles.Add"
4184: profile14 = ps13.Profiles.Add(plane12)
4185: stepName = "profile14.Circles2d.AddByCenterRadius"
4186: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.03, 0), Coordinate(profile14, 0.0, 0.0, 0.03, 1), 0.005)
4187: stepName = "profile14.Relations2d.AddFix"
4188: profile14.Relations2d.AddFix(circle15)
4189: stepName = "profile14.Dimensions.Constraint"
4190: profile14.Dimensions.Constraint = False
4191: stepName = "profile14.Dimensions.AddCircularDiameter"
4192: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
4193: stepName = "profile14.End"
4194: validation17 = profile14.[End](1)
4195: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
4196: stepName = "profile14.Visible"
4197: profile14.Visible = False
4198: stepName = "helpers.ValidateLoftSections"
4199: array64 = TypedArray("Profile", New Object() {profile3, profile14})
4200: array65 = TypedArray("Object", New Object() {plane1, plane12})
4201: ValidateLoftSections(array64, array65)
4202: stepName = "helpers.BodyVolume"
4203: volume18 = BodyVolume(doc)
4204: stepName = "doc.Models.AddLoftedProtrusion"
4205: array66 = TypedArray("Profile", New Object() {profile3, profile14})
4206: array67 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
4207: array68 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1)}), TypedArray("Double", New Object() {0, 0})})
4208: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array66, array67, array68, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
4209: stepName = "helpers.CheckFeature"
4210: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
4211: stepName = "model.LoftedProtrusions.Item"
4212: feature19 = model.LoftedProtrusions.Item(1)
            Case "P11b"
4214: stepName = "helpers.BasePlane"
4215: plane1 = BasePlane(doc, "XY")
4216: stepName = "doc.ProfileSets.Add"
4217: ps2 = doc.ProfileSets.Add()
4218: stepName = "ps2.Profiles.Add"
4219: profile3 = ps2.Profiles.Add(plane1)
4220: stepName = "profile3.Lines2d.AddBy2Points"
4221: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
4222: stepName = "profile3.Lines2d.AddBy2Points"
4223: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
4224: stepName = "profile3.Lines2d.AddBy2Points"
4225: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
4226: stepName = "profile3.Lines2d.AddBy2Points"
4227: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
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
4247: validation10 = profile3.[End](1)
4248: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4249: stepName = "profile3.Visible"
4250: profile3.Visible = False
4251: stepName = "helpers.BasePlane"
4252: plane11 = BasePlane(doc, "XY")
4253: stepName = "doc.RefPlanes.AddParallelByDistance"
4254: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.04, PlaneSide(plane11, 2, 2))
4255: stepName = "doc.ProfileSets.Add"
4256: ps13 = doc.ProfileSets.Add()
4257: stepName = "ps13.Profiles.Add"
4258: profile14 = ps13.Profiles.Add(plane12)
4259: stepName = "profile14.Circles2d.AddByCenterRadius"
4260: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.04, 0), Coordinate(profile14, 0.0, 0.0, 0.04, 1), 0.005)
4261: stepName = "profile14.Relations2d.AddFix"
4262: profile14.Relations2d.AddFix(circle15)
4263: stepName = "profile14.Dimensions.Constraint"
4264: profile14.Dimensions.Constraint = False
4265: stepName = "profile14.Dimensions.AddCircularDiameter"
4266: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
4267: stepName = "profile14.End"
4268: validation17 = profile14.[End](1)
4269: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
4270: stepName = "profile14.Visible"
4271: profile14.Visible = False
4272: stepName = "helpers.ValidateLoftSections"
4273: array69 = TypedArray("Profile", New Object() {profile3, profile14})
4274: array70 = TypedArray("Object", New Object() {plane1, plane12})
4275: ValidateLoftSections(array69, array70)
4276: stepName = "helpers.BodyVolume"
4277: volume18 = BodyVolume(doc)
4278: stepName = "doc.Models.AddLoftedProtrusion"
4279: array71 = TypedArray("Profile", New Object() {profile3, profile14})
4280: array72 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
4281: array73 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1)}), TypedArray("Double", New Object() {0, 0})})
4282: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array71, array72, array73, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
4283: stepName = "helpers.CheckFeature"
4284: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
4285: stepName = "model.LoftedProtrusions.Item"
4286: feature19 = model.LoftedProtrusions.Item(1)
            Case "P12a"
4288: stepName = "helpers.ParametricPlate"
4289: model = ParametricPlate(doc, "plate_w", 20, 30, 10, "plate_w/2")
4290: stepName = "helpers.CheckFeature"
4291: CheckFeature(doc, model, 0.0, "add", "parametric plate", True)
            Case "P12b"
4293: stepName = "helpers.ParametricPlate"
4294: model = ParametricPlate(doc, "plate_w", 25, 30, 12.5, "plate_w/2")
4295: stepName = "helpers.CheckFeature"
4296: CheckFeature(doc, model, 0.0, "add", "parametric plate", True)
            Case "P13a"
4298: stepName = "helpers.BasePlane"
4299: plane1 = BasePlane(doc, "XY")
4300: stepName = "doc.RefPlanes.AddParallelByDistance"
4301: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.015, PlaneSide(plane1, 2, 2))
4302: stepName = "doc.ProfileSets.Add"
4303: ps3 = doc.ProfileSets.Add()
4304: stepName = "ps3.Profiles.Add"
4305: profile4 = ps3.Profiles.Add(plane2)
4306: stepName = "profile4.Circles2d.AddByCenterRadius"
4307: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.015, 0), Coordinate(profile4, 0.0, 0.0, 0.015, 1), 0.005)
4308: stepName = "profile4.Relations2d.AddFix"
4309: profile4.Relations2d.AddFix(circle5)
4310: stepName = "profile4.Dimensions.Constraint"
4311: profile4.Dimensions.Constraint = False
4312: stepName = "profile4.Dimensions.AddCircularDiameter"
4313: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
4314: stepName = "profile4.End"
4315: validation7 = profile4.[End](12)
4316: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
4317: stepName = "profile4.Visible"
4318: profile4.Visible = False
4319: stepName = "helpers.BodyVolume"
4320: volume8 = BodyVolume(doc)
4321: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4322: array74 = TypedArray("Profile", New Object() {profile4})
4323: model = doc.Models.AddFiniteExtrudedProtrusion(1, array74, PlaneSide(plane2, 2, 2), 0.005)
4324: stepName = "helpers.CheckFeature"
4325: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4326: stepName = "model.ExtrudedProtrusions.Item"
4327: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P13b"
4329: stepName = "helpers.BasePlane"
4330: plane1 = BasePlane(doc, "XY")
4331: stepName = "doc.RefPlanes.AddParallelByDistance"
4332: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.02, PlaneSide(plane1, 2, 2))
4333: stepName = "doc.ProfileSets.Add"
4334: ps3 = doc.ProfileSets.Add()
4335: stepName = "ps3.Profiles.Add"
4336: profile4 = ps3.Profiles.Add(plane2)
4337: stepName = "profile4.Circles2d.AddByCenterRadius"
4338: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.02, 0), Coordinate(profile4, 0.0, 0.0, 0.02, 1), 0.005)
4339: stepName = "profile4.Relations2d.AddFix"
4340: profile4.Relations2d.AddFix(circle5)
4341: stepName = "profile4.Dimensions.Constraint"
4342: profile4.Dimensions.Constraint = False
4343: stepName = "profile4.Dimensions.AddCircularDiameter"
4344: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
4345: stepName = "profile4.End"
4346: validation7 = profile4.[End](12)
4347: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
4348: stepName = "profile4.Visible"
4349: profile4.Visible = False
4350: stepName = "helpers.BodyVolume"
4351: volume8 = BodyVolume(doc)
4352: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4353: array75 = TypedArray("Profile", New Object() {profile4})
4354: model = doc.Models.AddFiniteExtrudedProtrusion(1, array75, PlaneSide(plane2, 2, 2), 0.005)
4355: stepName = "helpers.CheckFeature"
4356: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4357: stepName = "model.ExtrudedProtrusions.Item"
4358: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P14a"
4360: stepName = "helpers.Path3D"
4361: array76 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 0.02, 0.0, 0.0, 0.02, 0.02, 0.01})
4362: path1 = Path3D(doc, array76)
4363: stepName = "helpers.BasePlane"
4364: plane2 = BasePlane(doc, "YZ")
4365: stepName = "doc.ProfileSets.Add"
4366: ps3 = doc.ProfileSets.Add()
4367: stepName = "ps3.Profiles.Add"
4368: profile4 = ps3.Profiles.Add(plane2)
4369: stepName = "profile4.Circles2d.AddByCenterRadius"
4370: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.0, 0), Coordinate(profile4, 0.0, 0.0, 0.0, 1), 0.0015)
4371: stepName = "profile4.Relations2d.AddFix"
4372: profile4.Relations2d.AddFix(circle5)
4373: stepName = "profile4.Dimensions.Constraint"
4374: profile4.Dimensions.Constraint = False
4375: stepName = "profile4.Dimensions.AddCircularDiameter"
4376: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
4377: stepName = "profile4.End"
4378: validation7 = profile4.[End](1)
4379: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
4380: stepName = "profile4.Visible"
4381: profile4.Visible = False
4382: stepName = "helpers.BodyVolume"
4383: volume8 = BodyVolume(doc)
4384: stepName = "helpers.Sweep3D"
4385: model = Sweep3D(doc, path1, profile4)
4386: stepName = "helpers.CheckFeature"
4387: CheckFeature(doc, model, volume8, "add", "doc.Models.AddSweptProtrusion", True)
4388: stepName = "model.SweptProtrusions.Item"
4389: feature9 = model.SweptProtrusions.Item(1)
            Case "P14b"
4391: stepName = "helpers.Path3D"
4392: array77 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 0.02, 0.0, 0.0, 0.02, 0.02, 0.015})
4393: path1 = Path3D(doc, array77)
4394: stepName = "helpers.BasePlane"
4395: plane2 = BasePlane(doc, "YZ")
4396: stepName = "doc.ProfileSets.Add"
4397: ps3 = doc.ProfileSets.Add()
4398: stepName = "ps3.Profiles.Add"
4399: profile4 = ps3.Profiles.Add(plane2)
4400: stepName = "profile4.Circles2d.AddByCenterRadius"
4401: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.0, 0), Coordinate(profile4, 0.0, 0.0, 0.0, 1), 0.0015)
4402: stepName = "profile4.Relations2d.AddFix"
4403: profile4.Relations2d.AddFix(circle5)
4404: stepName = "profile4.Dimensions.Constraint"
4405: profile4.Dimensions.Constraint = False
4406: stepName = "profile4.Dimensions.AddCircularDiameter"
4407: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
4408: stepName = "profile4.End"
4409: validation7 = profile4.[End](1)
4410: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
4411: stepName = "profile4.Visible"
4412: profile4.Visible = False
4413: stepName = "helpers.BodyVolume"
4414: volume8 = BodyVolume(doc)
4415: stepName = "helpers.Sweep3D"
4416: model = Sweep3D(doc, path1, profile4)
4417: stepName = "helpers.CheckFeature"
4418: CheckFeature(doc, model, volume8, "add", "doc.Models.AddSweptProtrusion", True)
4419: stepName = "model.SweptProtrusions.Item"
4420: feature9 = model.SweptProtrusions.Item(1)
            Case "P15a"
4422: stepName = "helpers.BasePlane"
4423: plane1 = BasePlane(doc, "XY")
4424: stepName = "doc.ProfileSets.Add"
4425: ps2 = doc.ProfileSets.Add()
4426: stepName = "ps2.Profiles.Add"
4427: profile3 = ps2.Profiles.Add(plane1)
4428: stepName = "profile3.Lines2d.AddBy2Points"
4429: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4430: stepName = "profile3.Lines2d.AddBy2Points"
4431: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4432: stepName = "profile3.Lines2d.AddBy2Points"
4433: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4434: stepName = "profile3.Lines2d.AddBy2Points"
4435: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4436: stepName = "profile3.Relations2d.AddKeypoint"
4437: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4438: stepName = "profile3.Relations2d.AddKeypoint"
4439: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4440: stepName = "profile3.Relations2d.AddKeypoint"
4441: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4442: stepName = "profile3.Relations2d.AddKeypoint"
4443: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4444: stepName = "profile3.Relations2d.AddFix"
4445: profile3.Relations2d.AddFix(line4)
4446: stepName = "profile3.Relations2d.AddFix"
4447: profile3.Relations2d.AddFix(line6)
4448: stepName = "profile3.Dimensions.Constraint"
4449: profile3.Dimensions.Constraint = False
4450: stepName = "profile3.Dimensions.AddLength"
4451: dimension8 = profile3.Dimensions.AddLength(line4)
4452: stepName = "profile3.Dimensions.AddLength"
4453: dimension9 = profile3.Dimensions.AddLength(line5)
4454: stepName = "profile3.End"
4455: validation10 = profile3.[End](12)
4456: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4457: stepName = "profile3.Visible"
4458: profile3.Visible = False
4459: stepName = "helpers.BodyVolume"
4460: volume11 = BodyVolume(doc)
4461: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4462: array78 = TypedArray("Profile", New Object() {profile3})
4463: model = doc.Models.AddFiniteExtrudedProtrusion(1, array78, PlaneSide(plane1, 2, 2), 0.01)
4464: stepName = "helpers.CheckFeature"
4465: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4466: stepName = "model.ExtrudedProtrusions.Item"
4467: feature12 = model.ExtrudedProtrusions.Item(1)
4468: stepName = "helpers.ApplyAppearance"
4469: ApplyAppearance(doc, model, "red", "model")
            Case "P15b"
4471: stepName = "helpers.BasePlane"
4472: plane1 = BasePlane(doc, "XY")
4473: stepName = "doc.ProfileSets.Add"
4474: ps2 = doc.ProfileSets.Add()
4475: stepName = "ps2.Profiles.Add"
4476: profile3 = ps2.Profiles.Add(plane1)
4477: stepName = "profile3.Lines2d.AddBy2Points"
4478: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4479: stepName = "profile3.Lines2d.AddBy2Points"
4480: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4481: stepName = "profile3.Lines2d.AddBy2Points"
4482: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4483: stepName = "profile3.Lines2d.AddBy2Points"
4484: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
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
4508: stepName = "helpers.BodyVolume"
4509: volume11 = BodyVolume(doc)
4510: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4511: array79 = TypedArray("Profile", New Object() {profile3})
4512: model = doc.Models.AddFiniteExtrudedProtrusion(1, array79, PlaneSide(plane1, 2, 2), 0.01)
4513: stepName = "helpers.CheckFeature"
4514: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4515: stepName = "model.ExtrudedProtrusions.Item"
4516: feature12 = model.ExtrudedProtrusions.Item(1)
4517: stepName = "helpers.ApplyAppearance"
4518: ApplyAppearance(doc, model, "red", "model")
4519: stepName = "helpers.ApplyAppearance"
4520: ApplyAppearance(doc, model, "red", "model")
4521: stepName = "helpers.FaceAt"
4522: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
4523: stepName = "helpers.ApplyAppearance"
4524: ApplyAppearance(doc, face13, "blue", "face")
            Case "P16a"
4526: stepName = "helpers.BasePlane"
4527: plane1 = BasePlane(doc, "XY")
4528: stepName = "doc.ProfileSets.Add"
4529: ps2 = doc.ProfileSets.Add()
4530: stepName = "ps2.Profiles.Add"
4531: profile3 = ps2.Profiles.Add(plane1)
4532: stepName = "profile3.Circles2d.AddByCenterRadius"
4533: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
4534: stepName = "profile3.Relations2d.AddFix"
4535: profile3.Relations2d.AddFix(circle4)
4536: stepName = "profile3.Dimensions.Constraint"
4537: profile3.Dimensions.Constraint = False
4538: stepName = "profile3.Dimensions.AddCircularDiameter"
4539: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
4540: stepName = "profile3.End"
4541: validation6 = profile3.[End](12)
4542: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
4543: stepName = "profile3.Visible"
4544: profile3.Visible = False
4545: stepName = "helpers.BodyVolume"
4546: volume7 = BodyVolume(doc)
4547: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4548: array80 = TypedArray("Profile", New Object() {profile3})
4549: model = doc.Models.AddFiniteExtrudedProtrusion(1, array80, PlaneSide(plane1, 2, 2), 0.02)
4550: stepName = "helpers.CheckFeature"
4551: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4552: stepName = "model.ExtrudedProtrusions.Item"
4553: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "S01a"
4555: stepName = "helpers.BasePlane"
4556: plane1 = BasePlane(doc, "XY")
4557: stepName = "doc.ProfileSets.Add"
4558: ps2 = doc.ProfileSets.Add()
4559: stepName = "ps2.Profiles.Add"
4560: profile3 = ps2.Profiles.Add(plane1)
4561: stepName = "profile3.Lines2d.AddBy2Points"
4562: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4563: stepName = "profile3.Lines2d.AddBy2Points"
4564: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4565: stepName = "profile3.Lines2d.AddBy2Points"
4566: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4567: stepName = "profile3.Lines2d.AddBy2Points"
4568: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4569: stepName = "profile3.Relations2d.AddKeypoint"
4570: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4571: stepName = "profile3.Relations2d.AddKeypoint"
4572: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4573: stepName = "profile3.Relations2d.AddKeypoint"
4574: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4575: stepName = "profile3.Relations2d.AddKeypoint"
4576: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4577: stepName = "profile3.Relations2d.AddFix"
4578: profile3.Relations2d.AddFix(line4)
4579: stepName = "profile3.Relations2d.AddFix"
4580: profile3.Relations2d.AddFix(line6)
4581: stepName = "profile3.Dimensions.Constraint"
4582: profile3.Dimensions.Constraint = False
4583: stepName = "profile3.Dimensions.AddLength"
4584: dimension8 = profile3.Dimensions.AddLength(line4)
4585: stepName = "profile3.Dimensions.AddLength"
4586: dimension9 = profile3.Dimensions.AddLength(line5)
4587: stepName = "profile3.End"
4588: validation10 = profile3.[End](12)
4589: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4590: stepName = "profile3.Visible"
4591: profile3.Visible = False
4592: stepName = "doc.SetGlobalParameter"
4593: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4594: stepName = "doc.SetGlobalParameter"
4595: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4596: stepName = "doc.SetGlobalParameter"
4597: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4598: stepName = "helpers.BodyVolume"
4599: volume11 = BodyVolume(doc)
4600: stepName = "doc.Models.AddBaseTab"
4601: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4602: stepName = "helpers.CheckFeature"
4603: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
            Case "S01b"
4605: stepName = "helpers.BasePlane"
4606: plane1 = BasePlane(doc, "XY")
4607: stepName = "doc.ProfileSets.Add"
4608: ps2 = doc.ProfileSets.Add()
4609: stepName = "ps2.Profiles.Add"
4610: profile3 = ps2.Profiles.Add(plane1)
4611: stepName = "profile3.Lines2d.AddBy2Points"
4612: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4613: stepName = "profile3.Lines2d.AddBy2Points"
4614: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4615: stepName = "profile3.Lines2d.AddBy2Points"
4616: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4617: stepName = "profile3.Lines2d.AddBy2Points"
4618: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4619: stepName = "profile3.Relations2d.AddKeypoint"
4620: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4621: stepName = "profile3.Relations2d.AddKeypoint"
4622: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4623: stepName = "profile3.Relations2d.AddKeypoint"
4624: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4625: stepName = "profile3.Relations2d.AddKeypoint"
4626: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4627: stepName = "profile3.Relations2d.AddFix"
4628: profile3.Relations2d.AddFix(line4)
4629: stepName = "profile3.Relations2d.AddFix"
4630: profile3.Relations2d.AddFix(line6)
4631: stepName = "profile3.Dimensions.Constraint"
4632: profile3.Dimensions.Constraint = False
4633: stepName = "profile3.Dimensions.AddLength"
4634: dimension8 = profile3.Dimensions.AddLength(line4)
4635: stepName = "profile3.Dimensions.AddLength"
4636: dimension9 = profile3.Dimensions.AddLength(line5)
4637: stepName = "profile3.End"
4638: validation10 = profile3.[End](12)
4639: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4640: stepName = "profile3.Visible"
4641: profile3.Visible = False
4642: stepName = "doc.SetGlobalParameter"
4643: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.0025)
4644: stepName = "doc.SetGlobalParameter"
4645: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4646: stepName = "doc.SetGlobalParameter"
4647: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4648: stepName = "helpers.BodyVolume"
4649: volume11 = BodyVolume(doc)
4650: stepName = "doc.Models.AddBaseTab"
4651: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4652: stepName = "helpers.CheckFeature"
4653: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
            Case "S02a"
4655: stepName = "helpers.BasePlane"
4656: plane1 = BasePlane(doc, "XY")
4657: stepName = "doc.ProfileSets.Add"
4658: ps2 = doc.ProfileSets.Add()
4659: stepName = "ps2.Profiles.Add"
4660: profile3 = ps2.Profiles.Add(plane1)
4661: stepName = "profile3.Lines2d.AddBy2Points"
4662: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4663: stepName = "profile3.Lines2d.AddBy2Points"
4664: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4665: stepName = "profile3.Lines2d.AddBy2Points"
4666: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4667: stepName = "profile3.Lines2d.AddBy2Points"
4668: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4669: stepName = "profile3.Relations2d.AddKeypoint"
4670: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4671: stepName = "profile3.Relations2d.AddKeypoint"
4672: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4673: stepName = "profile3.Relations2d.AddKeypoint"
4674: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4675: stepName = "profile3.Relations2d.AddKeypoint"
4676: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4677: stepName = "profile3.Relations2d.AddFix"
4678: profile3.Relations2d.AddFix(line4)
4679: stepName = "profile3.Relations2d.AddFix"
4680: profile3.Relations2d.AddFix(line6)
4681: stepName = "profile3.Dimensions.Constraint"
4682: profile3.Dimensions.Constraint = False
4683: stepName = "profile3.Dimensions.AddLength"
4684: dimension8 = profile3.Dimensions.AddLength(line4)
4685: stepName = "profile3.Dimensions.AddLength"
4686: dimension9 = profile3.Dimensions.AddLength(line5)
4687: stepName = "profile3.End"
4688: validation10 = profile3.[End](12)
4689: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4690: stepName = "profile3.Visible"
4691: profile3.Visible = False
4692: stepName = "doc.SetGlobalParameter"
4693: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4694: stepName = "doc.SetGlobalParameter"
4695: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4696: stepName = "doc.SetGlobalParameter"
4697: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4698: stepName = "helpers.BodyVolume"
4699: volume11 = BodyVolume(doc)
4700: stepName = "doc.Models.AddBaseTab"
4701: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4702: stepName = "helpers.CheckFeature"
4703: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4704: stepName = "helpers.EdgeAt"
4705: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4706: stepName = "helpers.FlangeDiagnostic"
4707: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4708: stepName = "helpers.BodyVolume"
4709: volume15 = BodyVolume(doc)
4710: stepName = "model.MultiEdgeFlanges.Add"
4711: array81 = TypedArray("Object", New Object() {edge12})
4712: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array81, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4713: stepName = "helpers.CheckFeature"
4714: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02b"
4716: stepName = "helpers.BasePlane"
4717: plane1 = BasePlane(doc, "XY")
4718: stepName = "doc.ProfileSets.Add"
4719: ps2 = doc.ProfileSets.Add()
4720: stepName = "ps2.Profiles.Add"
4721: profile3 = ps2.Profiles.Add(plane1)
4722: stepName = "profile3.Lines2d.AddBy2Points"
4723: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4724: stepName = "profile3.Lines2d.AddBy2Points"
4725: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4726: stepName = "profile3.Lines2d.AddBy2Points"
4727: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4728: stepName = "profile3.Lines2d.AddBy2Points"
4729: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4730: stepName = "profile3.Relations2d.AddKeypoint"
4731: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4732: stepName = "profile3.Relations2d.AddKeypoint"
4733: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4734: stepName = "profile3.Relations2d.AddKeypoint"
4735: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4736: stepName = "profile3.Relations2d.AddKeypoint"
4737: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4738: stepName = "profile3.Relations2d.AddFix"
4739: profile3.Relations2d.AddFix(line4)
4740: stepName = "profile3.Relations2d.AddFix"
4741: profile3.Relations2d.AddFix(line6)
4742: stepName = "profile3.Dimensions.Constraint"
4743: profile3.Dimensions.Constraint = False
4744: stepName = "profile3.Dimensions.AddLength"
4745: dimension8 = profile3.Dimensions.AddLength(line4)
4746: stepName = "profile3.Dimensions.AddLength"
4747: dimension9 = profile3.Dimensions.AddLength(line5)
4748: stepName = "profile3.End"
4749: validation10 = profile3.[End](12)
4750: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4751: stepName = "profile3.Visible"
4752: profile3.Visible = False
4753: stepName = "doc.SetGlobalParameter"
4754: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4755: stepName = "doc.SetGlobalParameter"
4756: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4757: stepName = "doc.SetGlobalParameter"
4758: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4759: stepName = "helpers.BodyVolume"
4760: volume11 = BodyVolume(doc)
4761: stepName = "doc.Models.AddBaseTab"
4762: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4763: stepName = "helpers.CheckFeature"
4764: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4765: stepName = "helpers.EdgeAt"
4766: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4767: stepName = "helpers.FlangeDiagnostic"
4768: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.025, 0.001, 0.44, 1.5707963267948966)
4769: stepName = "helpers.BodyVolume"
4770: volume15 = BodyVolume(doc)
4771: stepName = "model.MultiEdgeFlanges.Add"
4772: array82 = TypedArray("Object", New Object() {edge12})
4773: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array82, 2, 0.025, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4774: stepName = "helpers.CheckFeature"
4775: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02c"
4777: stepName = "helpers.BasePlane"
4778: plane1 = BasePlane(doc, "XY")
4779: stepName = "doc.ProfileSets.Add"
4780: ps2 = doc.ProfileSets.Add()
4781: stepName = "ps2.Profiles.Add"
4782: profile3 = ps2.Profiles.Add(plane1)
4783: stepName = "profile3.Lines2d.AddBy2Points"
4784: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4785: stepName = "profile3.Lines2d.AddBy2Points"
4786: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4787: stepName = "profile3.Lines2d.AddBy2Points"
4788: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4789: stepName = "profile3.Lines2d.AddBy2Points"
4790: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4791: stepName = "profile3.Relations2d.AddKeypoint"
4792: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4793: stepName = "profile3.Relations2d.AddKeypoint"
4794: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4795: stepName = "profile3.Relations2d.AddKeypoint"
4796: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4797: stepName = "profile3.Relations2d.AddKeypoint"
4798: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4799: stepName = "profile3.Relations2d.AddFix"
4800: profile3.Relations2d.AddFix(line4)
4801: stepName = "profile3.Relations2d.AddFix"
4802: profile3.Relations2d.AddFix(line6)
4803: stepName = "profile3.Dimensions.Constraint"
4804: profile3.Dimensions.Constraint = False
4805: stepName = "profile3.Dimensions.AddLength"
4806: dimension8 = profile3.Dimensions.AddLength(line4)
4807: stepName = "profile3.Dimensions.AddLength"
4808: dimension9 = profile3.Dimensions.AddLength(line5)
4809: stepName = "profile3.End"
4810: validation10 = profile3.[End](12)
4811: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4812: stepName = "profile3.Visible"
4813: profile3.Visible = False
4814: stepName = "doc.SetGlobalParameter"
4815: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4816: stepName = "doc.SetGlobalParameter"
4817: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4818: stepName = "doc.SetGlobalParameter"
4819: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4820: stepName = "helpers.BodyVolume"
4821: volume11 = BodyVolume(doc)
4822: stepName = "doc.Models.AddBaseTab"
4823: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4824: stepName = "helpers.CheckFeature"
4825: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4826: stepName = "helpers.EdgeAt"
4827: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4828: stepName = "helpers.FlangeDiagnostic"
4829: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.0471975511965976)
4830: stepName = "helpers.BodyVolume"
4831: volume15 = BodyVolume(doc)
4832: stepName = "model.MultiEdgeFlanges.Add"
4833: array83 = TypedArray("Object", New Object() {edge12})
4834: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array83, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.0471975511965976, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4835: stepName = "helpers.CheckFeature"
4836: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02d"
4838: stepName = "helpers.BasePlane"
4839: plane1 = BasePlane(doc, "XY")
4840: stepName = "doc.ProfileSets.Add"
4841: ps2 = doc.ProfileSets.Add()
4842: stepName = "ps2.Profiles.Add"
4843: profile3 = ps2.Profiles.Add(plane1)
4844: stepName = "profile3.Lines2d.AddBy2Points"
4845: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4846: stepName = "profile3.Lines2d.AddBy2Points"
4847: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4848: stepName = "profile3.Lines2d.AddBy2Points"
4849: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4850: stepName = "profile3.Lines2d.AddBy2Points"
4851: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4852: stepName = "profile3.Relations2d.AddKeypoint"
4853: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4854: stepName = "profile3.Relations2d.AddKeypoint"
4855: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4856: stepName = "profile3.Relations2d.AddKeypoint"
4857: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4858: stepName = "profile3.Relations2d.AddKeypoint"
4859: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4860: stepName = "profile3.Relations2d.AddFix"
4861: profile3.Relations2d.AddFix(line4)
4862: stepName = "profile3.Relations2d.AddFix"
4863: profile3.Relations2d.AddFix(line6)
4864: stepName = "profile3.Dimensions.Constraint"
4865: profile3.Dimensions.Constraint = False
4866: stepName = "profile3.Dimensions.AddLength"
4867: dimension8 = profile3.Dimensions.AddLength(line4)
4868: stepName = "profile3.Dimensions.AddLength"
4869: dimension9 = profile3.Dimensions.AddLength(line5)
4870: stepName = "profile3.End"
4871: validation10 = profile3.[End](12)
4872: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4873: stepName = "profile3.Visible"
4874: profile3.Visible = False
4875: stepName = "doc.SetGlobalParameter"
4876: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4877: stepName = "doc.SetGlobalParameter"
4878: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4879: stepName = "doc.SetGlobalParameter"
4880: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4881: stepName = "helpers.BodyVolume"
4882: volume11 = BodyVolume(doc)
4883: stepName = "doc.Models.AddBaseTab"
4884: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4885: stepName = "helpers.CheckFeature"
4886: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4887: stepName = "helpers.EdgeAt"
4888: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4889: stepName = "helpers.FlangeDiagnostic"
4890: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4891: stepName = "helpers.BodyVolume"
4892: volume15 = BodyVolume(doc)
4893: stepName = "model.MultiEdgeFlanges.Add"
4894: array84 = TypedArray("Object", New Object() {edge12})
4895: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array84, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igInsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4896: stepName = "helpers.CheckFeature"
4897: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02e"
4899: stepName = "helpers.BasePlane"
4900: plane1 = BasePlane(doc, "XY")
4901: stepName = "doc.ProfileSets.Add"
4902: ps2 = doc.ProfileSets.Add()
4903: stepName = "ps2.Profiles.Add"
4904: profile3 = ps2.Profiles.Add(plane1)
4905: stepName = "profile3.Lines2d.AddBy2Points"
4906: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4907: stepName = "profile3.Lines2d.AddBy2Points"
4908: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4909: stepName = "profile3.Lines2d.AddBy2Points"
4910: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4911: stepName = "profile3.Lines2d.AddBy2Points"
4912: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4913: stepName = "profile3.Relations2d.AddKeypoint"
4914: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4915: stepName = "profile3.Relations2d.AddKeypoint"
4916: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4917: stepName = "profile3.Relations2d.AddKeypoint"
4918: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4919: stepName = "profile3.Relations2d.AddKeypoint"
4920: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4921: stepName = "profile3.Relations2d.AddFix"
4922: profile3.Relations2d.AddFix(line4)
4923: stepName = "profile3.Relations2d.AddFix"
4924: profile3.Relations2d.AddFix(line6)
4925: stepName = "profile3.Dimensions.Constraint"
4926: profile3.Dimensions.Constraint = False
4927: stepName = "profile3.Dimensions.AddLength"
4928: dimension8 = profile3.Dimensions.AddLength(line4)
4929: stepName = "profile3.Dimensions.AddLength"
4930: dimension9 = profile3.Dimensions.AddLength(line5)
4931: stepName = "profile3.End"
4932: validation10 = profile3.[End](12)
4933: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4934: stepName = "profile3.Visible"
4935: profile3.Visible = False
4936: stepName = "doc.SetGlobalParameter"
4937: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4938: stepName = "doc.SetGlobalParameter"
4939: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4940: stepName = "doc.SetGlobalParameter"
4941: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4942: stepName = "helpers.BodyVolume"
4943: volume11 = BodyVolume(doc)
4944: stepName = "doc.Models.AddBaseTab"
4945: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4946: stepName = "helpers.CheckFeature"
4947: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4948: stepName = "helpers.EdgeAt"
4949: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4950: stepName = "helpers.FlangeDiagnostic"
4951: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4952: stepName = "helpers.BodyVolume"
4953: volume15 = BodyVolume(doc)
4954: stepName = "model.MultiEdgeFlanges.Add"
4955: array85 = TypedArray("Object", New Object() {edge12})
4956: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array85, 2, 0.02, ApiConstant("FeaturePropertyConstants", "igOutside"), System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4957: stepName = "helpers.CheckFeature"
4958: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02f"
4960: stepName = "helpers.BasePlane"
4961: plane1 = BasePlane(doc, "XY")
4962: stepName = "doc.ProfileSets.Add"
4963: ps2 = doc.ProfileSets.Add()
4964: stepName = "ps2.Profiles.Add"
4965: profile3 = ps2.Profiles.Add(plane1)
4966: stepName = "profile3.Lines2d.AddBy2Points"
4967: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4968: stepName = "profile3.Lines2d.AddBy2Points"
4969: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4970: stepName = "profile3.Lines2d.AddBy2Points"
4971: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4972: stepName = "profile3.Lines2d.AddBy2Points"
4973: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4974: stepName = "profile3.Relations2d.AddKeypoint"
4975: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4976: stepName = "profile3.Relations2d.AddKeypoint"
4977: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4978: stepName = "profile3.Relations2d.AddKeypoint"
4979: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4980: stepName = "profile3.Relations2d.AddKeypoint"
4981: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4982: stepName = "profile3.Relations2d.AddFix"
4983: profile3.Relations2d.AddFix(line4)
4984: stepName = "profile3.Relations2d.AddFix"
4985: profile3.Relations2d.AddFix(line6)
4986: stepName = "profile3.Dimensions.Constraint"
4987: profile3.Dimensions.Constraint = False
4988: stepName = "profile3.Dimensions.AddLength"
4989: dimension8 = profile3.Dimensions.AddLength(line4)
4990: stepName = "profile3.Dimensions.AddLength"
4991: dimension9 = profile3.Dimensions.AddLength(line5)
4992: stepName = "profile3.End"
4993: validation10 = profile3.[End](12)
4994: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4995: stepName = "profile3.Visible"
4996: profile3.Visible = False
4997: stepName = "doc.SetGlobalParameter"
4998: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4999: stepName = "doc.SetGlobalParameter"
5000: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5001: stepName = "doc.SetGlobalParameter"
5002: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5003: stepName = "helpers.BodyVolume"
5004: volume11 = BodyVolume(doc)
5005: stepName = "doc.Models.AddBaseTab"
5006: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5007: stepName = "helpers.CheckFeature"
5008: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5009: stepName = "helpers.EdgeAt"
5010: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5011: stepName = "helpers.FlangeExtent"
5012: extent13 = FlangeExtent(edge12, "width")
5013: stepName = "helpers.FlangeWidth1"
5014: width114 = FlangeWidth1(edge12, "width", 0.02, 0.05)
5015: stepName = "helpers.FlangeWidth2"
5016: width215 = FlangeWidth2(edge12, "width", 0.02, 0.05)
5017: stepName = "helpers.FlangeDiagnostic"
5018: diagnostic16 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5019: stepName = "helpers.BodyVolume"
5020: volume18 = BodyVolume(doc)
5021: stepName = "model.MultiEdgeFlanges.Add"
5022: array86 = TypedArray("Object", New Object() {edge12})
5023: flange17 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array86, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, extent13, width114, width215, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5024: stepName = "helpers.CheckFeature"
5025: CheckFeature(doc, flange17, volume18, "add", "model.MultiEdgeFlanges.Add", False)
5026: stepName = "helpers.PartialFlange"
5027: PartialFlange(doc, model, 0.02, 0.05, -1.0)
            Case "S02g"
5029: stepName = "helpers.BasePlane"
5030: plane1 = BasePlane(doc, "XY")
5031: stepName = "doc.ProfileSets.Add"
5032: ps2 = doc.ProfileSets.Add()
5033: stepName = "ps2.Profiles.Add"
5034: profile3 = ps2.Profiles.Add(plane1)
5035: stepName = "profile3.Lines2d.AddBy2Points"
5036: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5037: stepName = "profile3.Lines2d.AddBy2Points"
5038: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5039: stepName = "profile3.Lines2d.AddBy2Points"
5040: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5041: stepName = "profile3.Lines2d.AddBy2Points"
5042: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5043: stepName = "profile3.Relations2d.AddKeypoint"
5044: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5045: stepName = "profile3.Relations2d.AddKeypoint"
5046: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5047: stepName = "profile3.Relations2d.AddKeypoint"
5048: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5049: stepName = "profile3.Relations2d.AddKeypoint"
5050: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5051: stepName = "profile3.Relations2d.AddFix"
5052: profile3.Relations2d.AddFix(line4)
5053: stepName = "profile3.Relations2d.AddFix"
5054: profile3.Relations2d.AddFix(line6)
5055: stepName = "profile3.Dimensions.Constraint"
5056: profile3.Dimensions.Constraint = False
5057: stepName = "profile3.Dimensions.AddLength"
5058: dimension8 = profile3.Dimensions.AddLength(line4)
5059: stepName = "profile3.Dimensions.AddLength"
5060: dimension9 = profile3.Dimensions.AddLength(line5)
5061: stepName = "profile3.End"
5062: validation10 = profile3.[End](12)
5063: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5064: stepName = "profile3.Visible"
5065: profile3.Visible = False
5066: stepName = "doc.SetGlobalParameter"
5067: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5068: stepName = "doc.SetGlobalParameter"
5069: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5070: stepName = "doc.SetGlobalParameter"
5071: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5072: stepName = "helpers.BodyVolume"
5073: volume11 = BodyVolume(doc)
5074: stepName = "doc.Models.AddBaseTab"
5075: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5076: stepName = "helpers.CheckFeature"
5077: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5078: stepName = "helpers.EdgeAt"
5079: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5080: stepName = "helpers.FlangeExtent"
5081: extent13 = FlangeExtent(edge12, "offset")
5082: stepName = "helpers.FlangeWidth1"
5083: width114 = FlangeWidth1(edge12, "offset", 0.01, 0.03)
5084: stepName = "helpers.FlangeWidth2"
5085: width215 = FlangeWidth2(edge12, "offset", 0.01, 0.03)
5086: stepName = "helpers.FlangeDiagnostic"
5087: diagnostic16 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5088: stepName = "helpers.BodyVolume"
5089: volume18 = BodyVolume(doc)
5090: stepName = "model.MultiEdgeFlanges.Add"
5091: array87 = TypedArray("Object", New Object() {edge12})
5092: flange17 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array87, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, extent13, width114, width215, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5093: stepName = "helpers.CheckFeature"
5094: CheckFeature(doc, flange17, volume18, "add", "model.MultiEdgeFlanges.Add", False)
5095: stepName = "helpers.PartialFlange"
5096: PartialFlange(doc, model, 0.01, -1.0, 0.03)
            Case "S02h"
5098: stepName = "helpers.BasePlane"
5099: plane1 = BasePlane(doc, "XY")
5100: stepName = "doc.ProfileSets.Add"
5101: ps2 = doc.ProfileSets.Add()
5102: stepName = "ps2.Profiles.Add"
5103: profile3 = ps2.Profiles.Add(plane1)
5104: stepName = "profile3.Lines2d.AddBy2Points"
5105: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5106: stepName = "profile3.Lines2d.AddBy2Points"
5107: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5108: stepName = "profile3.Lines2d.AddBy2Points"
5109: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5110: stepName = "profile3.Lines2d.AddBy2Points"
5111: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5112: stepName = "profile3.Relations2d.AddKeypoint"
5113: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5114: stepName = "profile3.Relations2d.AddKeypoint"
5115: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5116: stepName = "profile3.Relations2d.AddKeypoint"
5117: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5118: stepName = "profile3.Relations2d.AddKeypoint"
5119: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5120: stepName = "profile3.Relations2d.AddFix"
5121: profile3.Relations2d.AddFix(line4)
5122: stepName = "profile3.Relations2d.AddFix"
5123: profile3.Relations2d.AddFix(line6)
5124: stepName = "profile3.Dimensions.Constraint"
5125: profile3.Dimensions.Constraint = False
5126: stepName = "profile3.Dimensions.AddLength"
5127: dimension8 = profile3.Dimensions.AddLength(line4)
5128: stepName = "profile3.Dimensions.AddLength"
5129: dimension9 = profile3.Dimensions.AddLength(line5)
5130: stepName = "profile3.End"
5131: validation10 = profile3.[End](12)
5132: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5133: stepName = "profile3.Visible"
5134: profile3.Visible = False
5135: stepName = "doc.SetGlobalParameter"
5136: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5137: stepName = "doc.SetGlobalParameter"
5138: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5139: stepName = "doc.SetGlobalParameter"
5140: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5141: stepName = "helpers.BodyVolume"
5142: volume11 = BodyVolume(doc)
5143: stepName = "doc.Models.AddBaseTab"
5144: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5145: stepName = "helpers.CheckFeature"
5146: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5147: stepName = "helpers.EdgeAt"
5148: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5149: stepName = "helpers.FlangeDiagnostic"
5150: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5151: stepName = "helpers.BodyVolume"
5152: volume15 = BodyVolume(doc)
5153: stepName = "model.MultiEdgeFlanges.Add"
5154: array88 = TypedArray("Object", New Object() {edge12})
5155: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array88, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5156: stepName = "helpers.CheckFeature"
5157: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5158: stepName = "helpers.FlangeRelief"
5159: FlangeRelief(flange14, "default", -1.0, 0.001)
            Case "S03a"
5161: stepName = "helpers.BasePlane"
5162: plane1 = BasePlane(doc, "XY")
5163: stepName = "doc.ProfileSets.Add"
5164: ps2 = doc.ProfileSets.Add()
5165: stepName = "ps2.Profiles.Add"
5166: profile3 = ps2.Profiles.Add(plane1)
5167: stepName = "profile3.Lines2d.AddBy2Points"
5168: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5169: stepName = "profile3.Lines2d.AddBy2Points"
5170: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5171: stepName = "profile3.Lines2d.AddBy2Points"
5172: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5173: stepName = "profile3.Lines2d.AddBy2Points"
5174: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5175: stepName = "profile3.Relations2d.AddKeypoint"
5176: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5177: stepName = "profile3.Relations2d.AddKeypoint"
5178: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5179: stepName = "profile3.Relations2d.AddKeypoint"
5180: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5181: stepName = "profile3.Relations2d.AddKeypoint"
5182: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5183: stepName = "profile3.Relations2d.AddFix"
5184: profile3.Relations2d.AddFix(line4)
5185: stepName = "profile3.Relations2d.AddFix"
5186: profile3.Relations2d.AddFix(line6)
5187: stepName = "profile3.Dimensions.Constraint"
5188: profile3.Dimensions.Constraint = False
5189: stepName = "profile3.Dimensions.AddLength"
5190: dimension8 = profile3.Dimensions.AddLength(line4)
5191: stepName = "profile3.Dimensions.AddLength"
5192: dimension9 = profile3.Dimensions.AddLength(line5)
5193: stepName = "profile3.End"
5194: validation10 = profile3.[End](12)
5195: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5196: stepName = "profile3.Visible"
5197: profile3.Visible = False
5198: stepName = "doc.SetGlobalParameter"
5199: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5200: stepName = "doc.SetGlobalParameter"
5201: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5202: stepName = "doc.SetGlobalParameter"
5203: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5204: stepName = "helpers.BodyVolume"
5205: volume11 = BodyVolume(doc)
5206: stepName = "doc.Models.AddBaseTab"
5207: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5208: stepName = "helpers.CheckFeature"
5209: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5210: stepName = "helpers.BodyVolume"
5211: volume12 = BodyVolume(doc)
5212: stepName = "helpers.MultiFlange"
5213: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
5214: stepName = "helpers.CheckFeature"
5215: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03b"
5217: stepName = "helpers.BasePlane"
5218: plane1 = BasePlane(doc, "XY")
5219: stepName = "doc.ProfileSets.Add"
5220: ps2 = doc.ProfileSets.Add()
5221: stepName = "ps2.Profiles.Add"
5222: profile3 = ps2.Profiles.Add(plane1)
5223: stepName = "profile3.Lines2d.AddBy2Points"
5224: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5225: stepName = "profile3.Lines2d.AddBy2Points"
5226: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5227: stepName = "profile3.Lines2d.AddBy2Points"
5228: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5229: stepName = "profile3.Lines2d.AddBy2Points"
5230: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5231: stepName = "profile3.Relations2d.AddKeypoint"
5232: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5233: stepName = "profile3.Relations2d.AddKeypoint"
5234: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5235: stepName = "profile3.Relations2d.AddKeypoint"
5236: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5237: stepName = "profile3.Relations2d.AddKeypoint"
5238: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5239: stepName = "profile3.Relations2d.AddFix"
5240: profile3.Relations2d.AddFix(line4)
5241: stepName = "profile3.Relations2d.AddFix"
5242: profile3.Relations2d.AddFix(line6)
5243: stepName = "profile3.Dimensions.Constraint"
5244: profile3.Dimensions.Constraint = False
5245: stepName = "profile3.Dimensions.AddLength"
5246: dimension8 = profile3.Dimensions.AddLength(line4)
5247: stepName = "profile3.Dimensions.AddLength"
5248: dimension9 = profile3.Dimensions.AddLength(line5)
5249: stepName = "profile3.End"
5250: validation10 = profile3.[End](12)
5251: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5252: stepName = "profile3.Visible"
5253: profile3.Visible = False
5254: stepName = "doc.SetGlobalParameter"
5255: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5256: stepName = "doc.SetGlobalParameter"
5257: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5258: stepName = "doc.SetGlobalParameter"
5259: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5260: stepName = "helpers.BodyVolume"
5261: volume11 = BodyVolume(doc)
5262: stepName = "doc.Models.AddBaseTab"
5263: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5264: stepName = "helpers.CheckFeature"
5265: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5266: stepName = "helpers.BodyVolume"
5267: volume12 = BodyVolume(doc)
5268: stepName = "helpers.MultiFlange"
5269: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""square"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
5270: stepName = "helpers.CheckFeature"
5271: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03c"
5273: stepName = "helpers.BasePlane"
5274: plane1 = BasePlane(doc, "XY")
5275: stepName = "doc.ProfileSets.Add"
5276: ps2 = doc.ProfileSets.Add()
5277: stepName = "ps2.Profiles.Add"
5278: profile3 = ps2.Profiles.Add(plane1)
5279: stepName = "profile3.Lines2d.AddBy2Points"
5280: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5281: stepName = "profile3.Lines2d.AddBy2Points"
5282: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5283: stepName = "profile3.Lines2d.AddBy2Points"
5284: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5285: stepName = "profile3.Lines2d.AddBy2Points"
5286: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5287: stepName = "profile3.Relations2d.AddKeypoint"
5288: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5289: stepName = "profile3.Relations2d.AddKeypoint"
5290: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5291: stepName = "profile3.Relations2d.AddKeypoint"
5292: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5293: stepName = "profile3.Relations2d.AddKeypoint"
5294: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5295: stepName = "profile3.Relations2d.AddFix"
5296: profile3.Relations2d.AddFix(line4)
5297: stepName = "profile3.Relations2d.AddFix"
5298: profile3.Relations2d.AddFix(line6)
5299: stepName = "profile3.Dimensions.Constraint"
5300: profile3.Dimensions.Constraint = False
5301: stepName = "profile3.Dimensions.AddLength"
5302: dimension8 = profile3.Dimensions.AddLength(line4)
5303: stepName = "profile3.Dimensions.AddLength"
5304: dimension9 = profile3.Dimensions.AddLength(line5)
5305: stepName = "profile3.End"
5306: validation10 = profile3.[End](12)
5307: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5308: stepName = "profile3.Visible"
5309: profile3.Visible = False
5310: stepName = "doc.SetGlobalParameter"
5311: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5312: stepName = "doc.SetGlobalParameter"
5313: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5314: stepName = "doc.SetGlobalParameter"
5315: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5316: stepName = "helpers.BodyVolume"
5317: volume11 = BodyVolume(doc)
5318: stepName = "doc.Models.AddBaseTab"
5319: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5320: stepName = "helpers.CheckFeature"
5321: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5322: stepName = "helpers.BodyVolume"
5323: volume12 = BodyVolume(doc)
5324: stepName = "helpers.MultiFlange"
5325: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""tear"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
5326: stepName = "helpers.CheckFeature"
5327: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03d"
5329: stepName = "helpers.BasePlane"
5330: plane1 = BasePlane(doc, "XY")
5331: stepName = "doc.ProfileSets.Add"
5332: ps2 = doc.ProfileSets.Add()
5333: stepName = "ps2.Profiles.Add"
5334: profile3 = ps2.Profiles.Add(plane1)
5335: stepName = "profile3.Lines2d.AddBy2Points"
5336: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5337: stepName = "profile3.Lines2d.AddBy2Points"
5338: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5339: stepName = "profile3.Lines2d.AddBy2Points"
5340: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5341: stepName = "profile3.Lines2d.AddBy2Points"
5342: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5343: stepName = "profile3.Relations2d.AddKeypoint"
5344: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5345: stepName = "profile3.Relations2d.AddKeypoint"
5346: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5347: stepName = "profile3.Relations2d.AddKeypoint"
5348: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5349: stepName = "profile3.Relations2d.AddKeypoint"
5350: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5351: stepName = "profile3.Relations2d.AddFix"
5352: profile3.Relations2d.AddFix(line4)
5353: stepName = "profile3.Relations2d.AddFix"
5354: profile3.Relations2d.AddFix(line6)
5355: stepName = "profile3.Dimensions.Constraint"
5356: profile3.Dimensions.Constraint = False
5357: stepName = "profile3.Dimensions.AddLength"
5358: dimension8 = profile3.Dimensions.AddLength(line4)
5359: stepName = "profile3.Dimensions.AddLength"
5360: dimension9 = profile3.Dimensions.AddLength(line5)
5361: stepName = "profile3.End"
5362: validation10 = profile3.[End](12)
5363: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5364: stepName = "profile3.Visible"
5365: profile3.Visible = False
5366: stepName = "doc.SetGlobalParameter"
5367: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5368: stepName = "doc.SetGlobalParameter"
5369: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5370: stepName = "doc.SetGlobalParameter"
5371: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5372: stepName = "helpers.BodyVolume"
5373: volume11 = BodyVolume(doc)
5374: stepName = "doc.Models.AddBaseTab"
5375: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5376: stepName = "helpers.CheckFeature"
5377: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5378: stepName = "helpers.BodyVolume"
5379: volume12 = BodyVolume(doc)
5380: stepName = "helpers.MultiFlange"
5381: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":5,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
5382: stepName = "helpers.CheckFeature"
5383: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03e"
5385: stepName = "helpers.BasePlane"
5386: plane1 = BasePlane(doc, "XY")
5387: stepName = "doc.ProfileSets.Add"
5388: ps2 = doc.ProfileSets.Add()
5389: stepName = "ps2.Profiles.Add"
5390: profile3 = ps2.Profiles.Add(plane1)
5391: stepName = "profile3.Lines2d.AddBy2Points"
5392: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5393: stepName = "profile3.Lines2d.AddBy2Points"
5394: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5395: stepName = "profile3.Lines2d.AddBy2Points"
5396: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5397: stepName = "profile3.Lines2d.AddBy2Points"
5398: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5399: stepName = "profile3.Relations2d.AddKeypoint"
5400: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5401: stepName = "profile3.Relations2d.AddKeypoint"
5402: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5403: stepName = "profile3.Relations2d.AddKeypoint"
5404: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5405: stepName = "profile3.Relations2d.AddKeypoint"
5406: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5407: stepName = "profile3.Relations2d.AddFix"
5408: profile3.Relations2d.AddFix(line4)
5409: stepName = "profile3.Relations2d.AddFix"
5410: profile3.Relations2d.AddFix(line6)
5411: stepName = "profile3.Dimensions.Constraint"
5412: profile3.Dimensions.Constraint = False
5413: stepName = "profile3.Dimensions.AddLength"
5414: dimension8 = profile3.Dimensions.AddLength(line4)
5415: stepName = "profile3.Dimensions.AddLength"
5416: dimension9 = profile3.Dimensions.AddLength(line5)
5417: stepName = "profile3.End"
5418: validation10 = profile3.[End](12)
5419: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5420: stepName = "profile3.Visible"
5421: profile3.Visible = False
5422: stepName = "doc.SetGlobalParameter"
5423: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5424: stepName = "doc.SetGlobalParameter"
5425: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5426: stepName = "doc.SetGlobalParameter"
5427: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5428: stepName = "helpers.BodyVolume"
5429: volume11 = BodyVolume(doc)
5430: stepName = "doc.Models.AddBaseTab"
5431: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5432: stepName = "helpers.CheckFeature"
5433: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5434: stepName = "helpers.BodyVolume"
5435: volume12 = BodyVolume(doc)
5436: stepName = "helpers.MultiFlange"
5437: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.8}", 0.002, 0.001, 0.44)
5438: stepName = "helpers.CheckFeature"
5439: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S04a"
5441: stepName = "helpers.BasePlane"
5442: plane1 = BasePlane(doc, "XY")
5443: stepName = "doc.ProfileSets.Add"
5444: ps2 = doc.ProfileSets.Add()
5445: stepName = "ps2.Profiles.Add"
5446: profile3 = ps2.Profiles.Add(plane1)
5447: stepName = "profile3.Lines2d.AddBy2Points"
5448: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5449: stepName = "profile3.Lines2d.AddBy2Points"
5450: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5451: stepName = "profile3.Lines2d.AddBy2Points"
5452: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5453: stepName = "profile3.Lines2d.AddBy2Points"
5454: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5455: stepName = "profile3.Relations2d.AddKeypoint"
5456: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5457: stepName = "profile3.Relations2d.AddKeypoint"
5458: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5459: stepName = "profile3.Relations2d.AddKeypoint"
5460: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5461: stepName = "profile3.Relations2d.AddKeypoint"
5462: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5463: stepName = "profile3.Relations2d.AddFix"
5464: profile3.Relations2d.AddFix(line4)
5465: stepName = "profile3.Relations2d.AddFix"
5466: profile3.Relations2d.AddFix(line6)
5467: stepName = "profile3.Dimensions.Constraint"
5468: profile3.Dimensions.Constraint = False
5469: stepName = "profile3.Dimensions.AddLength"
5470: dimension8 = profile3.Dimensions.AddLength(line4)
5471: stepName = "profile3.Dimensions.AddLength"
5472: dimension9 = profile3.Dimensions.AddLength(line5)
5473: stepName = "profile3.End"
5474: validation10 = profile3.[End](12)
5475: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5476: stepName = "profile3.Visible"
5477: profile3.Visible = False
5478: stepName = "doc.SetGlobalParameter"
5479: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5480: stepName = "doc.SetGlobalParameter"
5481: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5482: stepName = "doc.SetGlobalParameter"
5483: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5484: stepName = "helpers.BodyVolume"
5485: volume11 = BodyVolume(doc)
5486: stepName = "doc.Models.AddBaseTab"
5487: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5488: stepName = "helpers.CheckFeature"
5489: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5490: stepName = "helpers.EdgeAt"
5491: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5492: stepName = "helpers.FlangeDiagnostic"
5493: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5494: stepName = "helpers.BodyVolume"
5495: volume15 = BodyVolume(doc)
5496: stepName = "model.MultiEdgeFlanges.Add"
5497: array89 = TypedArray("Object", New Object() {edge12})
5498: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array89, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5499: stepName = "helpers.CheckFeature"
5500: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5501: stepName = "helpers.BodyVolume"
5502: volume16 = BodyVolume(doc)
5503: stepName = "helpers.MakeHem"
5504: hem17 = MakeHem(doc, model, "single", "-Y", 0.001, 0.008, 0.002, 0.44)
5505: stepName = "helpers.CheckFeature"
5506: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04b"
5508: stepName = "helpers.BasePlane"
5509: plane1 = BasePlane(doc, "XY")
5510: stepName = "doc.ProfileSets.Add"
5511: ps2 = doc.ProfileSets.Add()
5512: stepName = "ps2.Profiles.Add"
5513: profile3 = ps2.Profiles.Add(plane1)
5514: stepName = "profile3.Lines2d.AddBy2Points"
5515: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5516: stepName = "profile3.Lines2d.AddBy2Points"
5517: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5518: stepName = "profile3.Lines2d.AddBy2Points"
5519: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5520: stepName = "profile3.Lines2d.AddBy2Points"
5521: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5522: stepName = "profile3.Relations2d.AddKeypoint"
5523: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5524: stepName = "profile3.Relations2d.AddKeypoint"
5525: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5526: stepName = "profile3.Relations2d.AddKeypoint"
5527: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5528: stepName = "profile3.Relations2d.AddKeypoint"
5529: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5530: stepName = "profile3.Relations2d.AddFix"
5531: profile3.Relations2d.AddFix(line4)
5532: stepName = "profile3.Relations2d.AddFix"
5533: profile3.Relations2d.AddFix(line6)
5534: stepName = "profile3.Dimensions.Constraint"
5535: profile3.Dimensions.Constraint = False
5536: stepName = "profile3.Dimensions.AddLength"
5537: dimension8 = profile3.Dimensions.AddLength(line4)
5538: stepName = "profile3.Dimensions.AddLength"
5539: dimension9 = profile3.Dimensions.AddLength(line5)
5540: stepName = "profile3.End"
5541: validation10 = profile3.[End](12)
5542: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5543: stepName = "profile3.Visible"
5544: profile3.Visible = False
5545: stepName = "doc.SetGlobalParameter"
5546: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5547: stepName = "doc.SetGlobalParameter"
5548: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5549: stepName = "doc.SetGlobalParameter"
5550: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5551: stepName = "helpers.BodyVolume"
5552: volume11 = BodyVolume(doc)
5553: stepName = "doc.Models.AddBaseTab"
5554: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5555: stepName = "helpers.CheckFeature"
5556: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5557: stepName = "helpers.EdgeAt"
5558: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5559: stepName = "helpers.FlangeDiagnostic"
5560: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5561: stepName = "helpers.BodyVolume"
5562: volume15 = BodyVolume(doc)
5563: stepName = "model.MultiEdgeFlanges.Add"
5564: array90 = TypedArray("Object", New Object() {edge12})
5565: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array90, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5566: stepName = "helpers.CheckFeature"
5567: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5568: stepName = "helpers.BodyVolume"
5569: volume16 = BodyVolume(doc)
5570: stepName = "helpers.MakeHem"
5571: hem17 = MakeHem(doc, model, "single", "-Y", 0.0015, 0.008, 0.002, 0.44)
5572: stepName = "helpers.CheckFeature"
5573: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04c"
5575: stepName = "helpers.BasePlane"
5576: plane1 = BasePlane(doc, "XY")
5577: stepName = "doc.ProfileSets.Add"
5578: ps2 = doc.ProfileSets.Add()
5579: stepName = "ps2.Profiles.Add"
5580: profile3 = ps2.Profiles.Add(plane1)
5581: stepName = "profile3.Lines2d.AddBy2Points"
5582: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5583: stepName = "profile3.Lines2d.AddBy2Points"
5584: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5585: stepName = "profile3.Lines2d.AddBy2Points"
5586: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5587: stepName = "profile3.Lines2d.AddBy2Points"
5588: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5589: stepName = "profile3.Relations2d.AddKeypoint"
5590: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5591: stepName = "profile3.Relations2d.AddKeypoint"
5592: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5593: stepName = "profile3.Relations2d.AddKeypoint"
5594: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5595: stepName = "profile3.Relations2d.AddKeypoint"
5596: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5597: stepName = "profile3.Relations2d.AddFix"
5598: profile3.Relations2d.AddFix(line4)
5599: stepName = "profile3.Relations2d.AddFix"
5600: profile3.Relations2d.AddFix(line6)
5601: stepName = "profile3.Dimensions.Constraint"
5602: profile3.Dimensions.Constraint = False
5603: stepName = "profile3.Dimensions.AddLength"
5604: dimension8 = profile3.Dimensions.AddLength(line4)
5605: stepName = "profile3.Dimensions.AddLength"
5606: dimension9 = profile3.Dimensions.AddLength(line5)
5607: stepName = "profile3.End"
5608: validation10 = profile3.[End](12)
5609: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5610: stepName = "profile3.Visible"
5611: profile3.Visible = False
5612: stepName = "doc.SetGlobalParameter"
5613: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5614: stepName = "doc.SetGlobalParameter"
5615: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5616: stepName = "doc.SetGlobalParameter"
5617: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5618: stepName = "helpers.BodyVolume"
5619: volume11 = BodyVolume(doc)
5620: stepName = "doc.Models.AddBaseTab"
5621: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5622: stepName = "helpers.CheckFeature"
5623: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5624: stepName = "helpers.EdgeAt"
5625: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5626: stepName = "helpers.FlangeDiagnostic"
5627: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5628: stepName = "helpers.BodyVolume"
5629: volume15 = BodyVolume(doc)
5630: stepName = "model.MultiEdgeFlanges.Add"
5631: array91 = TypedArray("Object", New Object() {edge12})
5632: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array91, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5633: stepName = "helpers.CheckFeature"
5634: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5635: stepName = "helpers.BodyVolume"
5636: volume16 = BodyVolume(doc)
5637: stepName = "helpers.MakeHem"
5638: hem17 = MakeHem(doc, model, "double", "-Y", -1.0, -1.0, 0.002, 0.44)
5639: stepName = "helpers.CheckFeature"
5640: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04d"
5642: stepName = "helpers.BasePlane"
5643: plane1 = BasePlane(doc, "XY")
5644: stepName = "doc.ProfileSets.Add"
5645: ps2 = doc.ProfileSets.Add()
5646: stepName = "ps2.Profiles.Add"
5647: profile3 = ps2.Profiles.Add(plane1)
5648: stepName = "profile3.Lines2d.AddBy2Points"
5649: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5650: stepName = "profile3.Lines2d.AddBy2Points"
5651: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5652: stepName = "profile3.Lines2d.AddBy2Points"
5653: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5654: stepName = "profile3.Lines2d.AddBy2Points"
5655: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5656: stepName = "profile3.Relations2d.AddKeypoint"
5657: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5658: stepName = "profile3.Relations2d.AddKeypoint"
5659: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5660: stepName = "profile3.Relations2d.AddKeypoint"
5661: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5662: stepName = "profile3.Relations2d.AddKeypoint"
5663: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5664: stepName = "profile3.Relations2d.AddFix"
5665: profile3.Relations2d.AddFix(line4)
5666: stepName = "profile3.Relations2d.AddFix"
5667: profile3.Relations2d.AddFix(line6)
5668: stepName = "profile3.Dimensions.Constraint"
5669: profile3.Dimensions.Constraint = False
5670: stepName = "profile3.Dimensions.AddLength"
5671: dimension8 = profile3.Dimensions.AddLength(line4)
5672: stepName = "profile3.Dimensions.AddLength"
5673: dimension9 = profile3.Dimensions.AddLength(line5)
5674: stepName = "profile3.End"
5675: validation10 = profile3.[End](12)
5676: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5677: stepName = "profile3.Visible"
5678: profile3.Visible = False
5679: stepName = "doc.SetGlobalParameter"
5680: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5681: stepName = "doc.SetGlobalParameter"
5682: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5683: stepName = "doc.SetGlobalParameter"
5684: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5685: stepName = "helpers.BodyVolume"
5686: volume11 = BodyVolume(doc)
5687: stepName = "doc.Models.AddBaseTab"
5688: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5689: stepName = "helpers.CheckFeature"
5690: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5691: stepName = "helpers.EdgeAt"
5692: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5693: stepName = "helpers.FlangeDiagnostic"
5694: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5695: stepName = "helpers.BodyVolume"
5696: volume15 = BodyVolume(doc)
5697: stepName = "model.MultiEdgeFlanges.Add"
5698: array92 = TypedArray("Object", New Object() {edge12})
5699: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array92, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5700: stepName = "helpers.CheckFeature"
5701: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5702: stepName = "helpers.BodyVolume"
5703: volume16 = BodyVolume(doc)
5704: stepName = "helpers.MakeHem"
5705: hem17 = MakeHem(doc, model, "teardrop", "-Y", -1.0, -1.0, 0.002, 0.44)
5706: stepName = "helpers.CheckFeature"
5707: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04e"
5709: stepName = "helpers.BasePlane"
5710: plane1 = BasePlane(doc, "XY")
5711: stepName = "doc.ProfileSets.Add"
5712: ps2 = doc.ProfileSets.Add()
5713: stepName = "ps2.Profiles.Add"
5714: profile3 = ps2.Profiles.Add(plane1)
5715: stepName = "profile3.Lines2d.AddBy2Points"
5716: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5717: stepName = "profile3.Lines2d.AddBy2Points"
5718: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5719: stepName = "profile3.Lines2d.AddBy2Points"
5720: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5721: stepName = "profile3.Lines2d.AddBy2Points"
5722: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5723: stepName = "profile3.Relations2d.AddKeypoint"
5724: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5725: stepName = "profile3.Relations2d.AddKeypoint"
5726: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5727: stepName = "profile3.Relations2d.AddKeypoint"
5728: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5729: stepName = "profile3.Relations2d.AddKeypoint"
5730: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5731: stepName = "profile3.Relations2d.AddFix"
5732: profile3.Relations2d.AddFix(line4)
5733: stepName = "profile3.Relations2d.AddFix"
5734: profile3.Relations2d.AddFix(line6)
5735: stepName = "profile3.Dimensions.Constraint"
5736: profile3.Dimensions.Constraint = False
5737: stepName = "profile3.Dimensions.AddLength"
5738: dimension8 = profile3.Dimensions.AddLength(line4)
5739: stepName = "profile3.Dimensions.AddLength"
5740: dimension9 = profile3.Dimensions.AddLength(line5)
5741: stepName = "profile3.End"
5742: validation10 = profile3.[End](12)
5743: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5744: stepName = "profile3.Visible"
5745: profile3.Visible = False
5746: stepName = "doc.SetGlobalParameter"
5747: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5748: stepName = "doc.SetGlobalParameter"
5749: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5750: stepName = "doc.SetGlobalParameter"
5751: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5752: stepName = "helpers.BodyVolume"
5753: volume11 = BodyVolume(doc)
5754: stepName = "doc.Models.AddBaseTab"
5755: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5756: stepName = "helpers.CheckFeature"
5757: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5758: stepName = "helpers.EdgeAt"
5759: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5760: stepName = "helpers.FlangeDiagnostic"
5761: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5762: stepName = "helpers.BodyVolume"
5763: volume15 = BodyVolume(doc)
5764: stepName = "model.MultiEdgeFlanges.Add"
5765: array93 = TypedArray("Object", New Object() {edge12})
5766: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array93, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5767: stepName = "helpers.CheckFeature"
5768: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5769: stepName = "helpers.BodyVolume"
5770: volume16 = BodyVolume(doc)
5771: stepName = "helpers.MakeHem"
5772: hem17 = MakeHem(doc, model, "rolled", "-Y", -1.0, -1.0, 0.002, 0.44)
5773: stepName = "helpers.CheckFeature"
5774: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04f"
5776: stepName = "helpers.BasePlane"
5777: plane1 = BasePlane(doc, "XY")
5778: stepName = "doc.ProfileSets.Add"
5779: ps2 = doc.ProfileSets.Add()
5780: stepName = "ps2.Profiles.Add"
5781: profile3 = ps2.Profiles.Add(plane1)
5782: stepName = "profile3.Lines2d.AddBy2Points"
5783: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5784: stepName = "profile3.Lines2d.AddBy2Points"
5785: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5786: stepName = "profile3.Lines2d.AddBy2Points"
5787: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5788: stepName = "profile3.Lines2d.AddBy2Points"
5789: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5790: stepName = "profile3.Relations2d.AddKeypoint"
5791: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5792: stepName = "profile3.Relations2d.AddKeypoint"
5793: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5794: stepName = "profile3.Relations2d.AddKeypoint"
5795: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5796: stepName = "profile3.Relations2d.AddKeypoint"
5797: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5798: stepName = "profile3.Relations2d.AddFix"
5799: profile3.Relations2d.AddFix(line4)
5800: stepName = "profile3.Relations2d.AddFix"
5801: profile3.Relations2d.AddFix(line6)
5802: stepName = "profile3.Dimensions.Constraint"
5803: profile3.Dimensions.Constraint = False
5804: stepName = "profile3.Dimensions.AddLength"
5805: dimension8 = profile3.Dimensions.AddLength(line4)
5806: stepName = "profile3.Dimensions.AddLength"
5807: dimension9 = profile3.Dimensions.AddLength(line5)
5808: stepName = "profile3.End"
5809: validation10 = profile3.[End](12)
5810: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5811: stepName = "profile3.Visible"
5812: profile3.Visible = False
5813: stepName = "doc.SetGlobalParameter"
5814: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5815: stepName = "doc.SetGlobalParameter"
5816: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5817: stepName = "doc.SetGlobalParameter"
5818: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5819: stepName = "helpers.BodyVolume"
5820: volume11 = BodyVolume(doc)
5821: stepName = "doc.Models.AddBaseTab"
5822: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5823: stepName = "helpers.CheckFeature"
5824: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5825: stepName = "helpers.EdgeAt"
5826: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5827: stepName = "helpers.FlangeDiagnostic"
5828: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5829: stepName = "helpers.BodyVolume"
5830: volume15 = BodyVolume(doc)
5831: stepName = "model.MultiEdgeFlanges.Add"
5832: array94 = TypedArray("Object", New Object() {edge12})
5833: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array94, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5834: stepName = "helpers.CheckFeature"
5835: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5836: stepName = "helpers.BodyVolume"
5837: volume16 = BodyVolume(doc)
5838: stepName = "helpers.MakeHem"
5839: hem17 = MakeHem(doc, model, "single", "+Y", 0.001, 0.008, 0.002, 0.44)
5840: stepName = "helpers.CheckFeature"
5841: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04g"
5843: stepName = "helpers.BasePlane"
5844: plane1 = BasePlane(doc, "XY")
5845: stepName = "doc.ProfileSets.Add"
5846: ps2 = doc.ProfileSets.Add()
5847: stepName = "ps2.Profiles.Add"
5848: profile3 = ps2.Profiles.Add(plane1)
5849: stepName = "profile3.Lines2d.AddBy2Points"
5850: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5851: stepName = "profile3.Lines2d.AddBy2Points"
5852: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5853: stepName = "profile3.Lines2d.AddBy2Points"
5854: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5855: stepName = "profile3.Lines2d.AddBy2Points"
5856: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5857: stepName = "profile3.Relations2d.AddKeypoint"
5858: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5859: stepName = "profile3.Relations2d.AddKeypoint"
5860: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5861: stepName = "profile3.Relations2d.AddKeypoint"
5862: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5863: stepName = "profile3.Relations2d.AddKeypoint"
5864: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5865: stepName = "profile3.Relations2d.AddFix"
5866: profile3.Relations2d.AddFix(line4)
5867: stepName = "profile3.Relations2d.AddFix"
5868: profile3.Relations2d.AddFix(line6)
5869: stepName = "profile3.Dimensions.Constraint"
5870: profile3.Dimensions.Constraint = False
5871: stepName = "profile3.Dimensions.AddLength"
5872: dimension8 = profile3.Dimensions.AddLength(line4)
5873: stepName = "profile3.Dimensions.AddLength"
5874: dimension9 = profile3.Dimensions.AddLength(line5)
5875: stepName = "profile3.End"
5876: validation10 = profile3.[End](12)
5877: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5878: stepName = "profile3.Visible"
5879: profile3.Visible = False
5880: stepName = "doc.SetGlobalParameter"
5881: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5882: stepName = "doc.SetGlobalParameter"
5883: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5884: stepName = "doc.SetGlobalParameter"
5885: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5886: stepName = "helpers.BodyVolume"
5887: volume11 = BodyVolume(doc)
5888: stepName = "doc.Models.AddBaseTab"
5889: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5890: stepName = "helpers.CheckFeature"
5891: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5892: stepName = "helpers.EdgeAt"
5893: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5894: stepName = "helpers.FlangeDiagnostic"
5895: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5896: stepName = "helpers.BodyVolume"
5897: volume15 = BodyVolume(doc)
5898: stepName = "model.MultiEdgeFlanges.Add"
5899: array95 = TypedArray("Object", New Object() {edge12})
5900: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array95, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5901: stepName = "helpers.CheckFeature"
5902: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5903: stepName = "helpers.BodyVolume"
5904: volume16 = BodyVolume(doc)
5905: stepName = "helpers.MakeHem"
5906: hem17 = MakeHem(doc, model, "single", "-Y", 0.001, 0.012, 0.002, 0.44)
5907: stepName = "helpers.CheckFeature"
5908: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S05a"
5910: stepName = "helpers.BasePlane"
5911: plane1 = BasePlane(doc, "XY")
5912: stepName = "doc.ProfileSets.Add"
5913: ps2 = doc.ProfileSets.Add()
5914: stepName = "ps2.Profiles.Add"
5915: profile3 = ps2.Profiles.Add(plane1)
5916: stepName = "profile3.Lines2d.AddBy2Points"
5917: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5918: stepName = "profile3.Lines2d.AddBy2Points"
5919: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5920: stepName = "profile3.Lines2d.AddBy2Points"
5921: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5922: stepName = "profile3.Lines2d.AddBy2Points"
5923: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5924: stepName = "profile3.Relations2d.AddKeypoint"
5925: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5926: stepName = "profile3.Relations2d.AddKeypoint"
5927: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5928: stepName = "profile3.Relations2d.AddKeypoint"
5929: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5930: stepName = "profile3.Relations2d.AddKeypoint"
5931: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5932: stepName = "profile3.Relations2d.AddFix"
5933: profile3.Relations2d.AddFix(line4)
5934: stepName = "profile3.Relations2d.AddFix"
5935: profile3.Relations2d.AddFix(line6)
5936: stepName = "profile3.Dimensions.Constraint"
5937: profile3.Dimensions.Constraint = False
5938: stepName = "profile3.Dimensions.AddLength"
5939: dimension8 = profile3.Dimensions.AddLength(line4)
5940: stepName = "profile3.Dimensions.AddLength"
5941: dimension9 = profile3.Dimensions.AddLength(line5)
5942: stepName = "profile3.End"
5943: validation10 = profile3.[End](12)
5944: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5945: stepName = "profile3.Visible"
5946: profile3.Visible = False
5947: stepName = "doc.SetGlobalParameter"
5948: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5949: stepName = "doc.SetGlobalParameter"
5950: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5951: stepName = "doc.SetGlobalParameter"
5952: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5953: stepName = "helpers.BodyVolume"
5954: volume11 = BodyVolume(doc)
5955: stepName = "doc.Models.AddBaseTab"
5956: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5957: stepName = "helpers.CheckFeature"
5958: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5959: stepName = "helpers.BodyVolume"
5960: volume12 = BodyVolume(doc)
5961: stepName = "helpers.MultiFlange"
5962: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
5963: stepName = "helpers.CheckFeature"
5964: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
5965: stepName = "helpers.MakeFlatPattern"
5966: MakeFlatPattern(doc, model)
            Case "S06a"
5968: stepName = "helpers.BasePlane"
5969: plane1 = BasePlane(doc, "XY")
5970: stepName = "doc.ProfileSets.Add"
5971: ps2 = doc.ProfileSets.Add()
5972: stepName = "ps2.Profiles.Add"
5973: profile3 = ps2.Profiles.Add(plane1)
5974: stepName = "profile3.Lines2d.AddBy2Points"
5975: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5976: stepName = "profile3.Lines2d.AddBy2Points"
5977: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5978: stepName = "profile3.Lines2d.AddBy2Points"
5979: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5980: stepName = "profile3.Lines2d.AddBy2Points"
5981: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5982: stepName = "profile3.Relations2d.AddKeypoint"
5983: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5984: stepName = "profile3.Relations2d.AddKeypoint"
5985: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5986: stepName = "profile3.Relations2d.AddKeypoint"
5987: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5988: stepName = "profile3.Relations2d.AddKeypoint"
5989: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5990: stepName = "profile3.Relations2d.AddFix"
5991: profile3.Relations2d.AddFix(line4)
5992: stepName = "profile3.Relations2d.AddFix"
5993: profile3.Relations2d.AddFix(line6)
5994: stepName = "profile3.Dimensions.Constraint"
5995: profile3.Dimensions.Constraint = False
5996: stepName = "profile3.Dimensions.AddLength"
5997: dimension8 = profile3.Dimensions.AddLength(line4)
5998: stepName = "profile3.Dimensions.AddLength"
5999: dimension9 = profile3.Dimensions.AddLength(line5)
6000: stepName = "profile3.End"
6001: validation10 = profile3.[End](12)
6002: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6003: stepName = "profile3.Visible"
6004: profile3.Visible = False
6005: stepName = "doc.SetGlobalParameter"
6006: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6007: stepName = "doc.SetGlobalParameter"
6008: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6009: stepName = "doc.SetGlobalParameter"
6010: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6011: stepName = "helpers.BodyVolume"
6012: volume11 = BodyVolume(doc)
6013: stepName = "doc.Models.AddBaseTab"
6014: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6015: stepName = "helpers.CheckFeature"
6016: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6017: stepName = "helpers.EdgeAt"
6018: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6019: stepName = "helpers.FlangeDiagnostic"
6020: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6021: stepName = "helpers.BodyVolume"
6022: volume15 = BodyVolume(doc)
6023: stepName = "model.MultiEdgeFlanges.Add"
6024: array96 = TypedArray("Object", New Object() {edge12})
6025: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array96, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), ApiConstant("FlangeFeatureConstants", "seFlangeBendReliefRound"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6026: stepName = "helpers.CheckFeature"
6027: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6028: stepName = "helpers.FlangeRelief"
6029: FlangeRelief(flange14, "round", 0.003, -1.0)
            Case "S06b"
6031: stepName = "helpers.BasePlane"
6032: plane1 = BasePlane(doc, "XY")
6033: stepName = "doc.ProfileSets.Add"
6034: ps2 = doc.ProfileSets.Add()
6035: stepName = "ps2.Profiles.Add"
6036: profile3 = ps2.Profiles.Add(plane1)
6037: stepName = "profile3.Lines2d.AddBy2Points"
6038: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6039: stepName = "profile3.Lines2d.AddBy2Points"
6040: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6041: stepName = "profile3.Lines2d.AddBy2Points"
6042: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6043: stepName = "profile3.Lines2d.AddBy2Points"
6044: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6045: stepName = "profile3.Relations2d.AddKeypoint"
6046: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6047: stepName = "profile3.Relations2d.AddKeypoint"
6048: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6049: stepName = "profile3.Relations2d.AddKeypoint"
6050: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6051: stepName = "profile3.Relations2d.AddKeypoint"
6052: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6053: stepName = "profile3.Relations2d.AddFix"
6054: profile3.Relations2d.AddFix(line4)
6055: stepName = "profile3.Relations2d.AddFix"
6056: profile3.Relations2d.AddFix(line6)
6057: stepName = "profile3.Dimensions.Constraint"
6058: profile3.Dimensions.Constraint = False
6059: stepName = "profile3.Dimensions.AddLength"
6060: dimension8 = profile3.Dimensions.AddLength(line4)
6061: stepName = "profile3.Dimensions.AddLength"
6062: dimension9 = profile3.Dimensions.AddLength(line5)
6063: stepName = "profile3.End"
6064: validation10 = profile3.[End](12)
6065: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6066: stepName = "profile3.Visible"
6067: profile3.Visible = False
6068: stepName = "doc.SetGlobalParameter"
6069: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6070: stepName = "doc.SetGlobalParameter"
6071: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6072: stepName = "doc.SetGlobalParameter"
6073: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6074: stepName = "helpers.BodyVolume"
6075: volume11 = BodyVolume(doc)
6076: stepName = "doc.Models.AddBaseTab"
6077: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6078: stepName = "helpers.CheckFeature"
6079: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6080: stepName = "helpers.EdgeAt"
6081: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6082: stepName = "helpers.FlangeDiagnostic"
6083: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6084: stepName = "helpers.BodyVolume"
6085: volume15 = BodyVolume(doc)
6086: stepName = "model.MultiEdgeFlanges.Add"
6087: array97 = TypedArray("Object", New Object() {edge12})
6088: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array97, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6089: stepName = "helpers.CheckFeature"
6090: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6091: stepName = "helpers.FlangeRelief"
6092: FlangeRelief(flange14, "straight", 0.003, -1.0)
            Case "S06c"
6094: stepName = "helpers.BasePlane"
6095: plane1 = BasePlane(doc, "XY")
6096: stepName = "doc.ProfileSets.Add"
6097: ps2 = doc.ProfileSets.Add()
6098: stepName = "ps2.Profiles.Add"
6099: profile3 = ps2.Profiles.Add(plane1)
6100: stepName = "profile3.Lines2d.AddBy2Points"
6101: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6102: stepName = "profile3.Lines2d.AddBy2Points"
6103: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6104: stepName = "profile3.Lines2d.AddBy2Points"
6105: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6106: stepName = "profile3.Lines2d.AddBy2Points"
6107: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6108: stepName = "profile3.Relations2d.AddKeypoint"
6109: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6110: stepName = "profile3.Relations2d.AddKeypoint"
6111: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6112: stepName = "profile3.Relations2d.AddKeypoint"
6113: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6114: stepName = "profile3.Relations2d.AddKeypoint"
6115: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6116: stepName = "profile3.Relations2d.AddFix"
6117: profile3.Relations2d.AddFix(line4)
6118: stepName = "profile3.Relations2d.AddFix"
6119: profile3.Relations2d.AddFix(line6)
6120: stepName = "profile3.Dimensions.Constraint"
6121: profile3.Dimensions.Constraint = False
6122: stepName = "profile3.Dimensions.AddLength"
6123: dimension8 = profile3.Dimensions.AddLength(line4)
6124: stepName = "profile3.Dimensions.AddLength"
6125: dimension9 = profile3.Dimensions.AddLength(line5)
6126: stepName = "profile3.End"
6127: validation10 = profile3.[End](12)
6128: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6129: stepName = "profile3.Visible"
6130: profile3.Visible = False
6131: stepName = "doc.SetGlobalParameter"
6132: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6133: stepName = "doc.SetGlobalParameter"
6134: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6135: stepName = "doc.SetGlobalParameter"
6136: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6137: stepName = "helpers.BodyVolume"
6138: volume11 = BodyVolume(doc)
6139: stepName = "doc.Models.AddBaseTab"
6140: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6141: stepName = "helpers.CheckFeature"
6142: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6143: stepName = "helpers.EdgeAt"
6144: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6145: stepName = "helpers.FlangeDiagnostic"
6146: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6147: stepName = "helpers.BodyVolume"
6148: volume15 = BodyVolume(doc)
6149: stepName = "model.MultiEdgeFlanges.Add"
6150: array98 = TypedArray("Object", New Object() {edge12})
6151: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array98, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6152: stepName = "helpers.CheckFeature"
6153: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6154: stepName = "helpers.FlangeRelief"
6155: FlangeRelief(flange14, "default", 0.003, -1.0)
            Case "S06d"
6157: stepName = "helpers.BasePlane"
6158: plane1 = BasePlane(doc, "XY")
6159: stepName = "doc.ProfileSets.Add"
6160: ps2 = doc.ProfileSets.Add()
6161: stepName = "ps2.Profiles.Add"
6162: profile3 = ps2.Profiles.Add(plane1)
6163: stepName = "profile3.Lines2d.AddBy2Points"
6164: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6165: stepName = "profile3.Lines2d.AddBy2Points"
6166: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6167: stepName = "profile3.Lines2d.AddBy2Points"
6168: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6169: stepName = "profile3.Lines2d.AddBy2Points"
6170: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6171: stepName = "profile3.Relations2d.AddKeypoint"
6172: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6173: stepName = "profile3.Relations2d.AddKeypoint"
6174: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6175: stepName = "profile3.Relations2d.AddKeypoint"
6176: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6177: stepName = "profile3.Relations2d.AddKeypoint"
6178: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6179: stepName = "profile3.Relations2d.AddFix"
6180: profile3.Relations2d.AddFix(line4)
6181: stepName = "profile3.Relations2d.AddFix"
6182: profile3.Relations2d.AddFix(line6)
6183: stepName = "profile3.Dimensions.Constraint"
6184: profile3.Dimensions.Constraint = False
6185: stepName = "profile3.Dimensions.AddLength"
6186: dimension8 = profile3.Dimensions.AddLength(line4)
6187: stepName = "profile3.Dimensions.AddLength"
6188: dimension9 = profile3.Dimensions.AddLength(line5)
6189: stepName = "profile3.End"
6190: validation10 = profile3.[End](12)
6191: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6192: stepName = "profile3.Visible"
6193: profile3.Visible = False
6194: stepName = "doc.SetGlobalParameter"
6195: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6196: stepName = "doc.SetGlobalParameter"
6197: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6198: stepName = "doc.SetGlobalParameter"
6199: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6200: stepName = "helpers.BodyVolume"
6201: volume11 = BodyVolume(doc)
6202: stepName = "doc.Models.AddBaseTab"
6203: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6204: stepName = "helpers.CheckFeature"
6205: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6206: stepName = "helpers.EdgeAt"
6207: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6208: stepName = "helpers.FlangeDiagnostic"
6209: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6210: stepName = "helpers.BodyVolume"
6211: volume15 = BodyVolume(doc)
6212: stepName = "model.MultiEdgeFlanges.Add"
6213: array99 = TypedArray("Object", New Object() {edge12})
6214: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array99, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), ApiConstant("FlangeFeatureConstants", "seFlangeBendReliefRound"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6215: stepName = "helpers.CheckFeature"
6216: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6217: stepName = "helpers.FlangeRelief"
6218: FlangeRelief(flange14, "round", -1.0, -1.0)
            Case "S07a"
6220: stepName = "helpers.BasePlane"
6221: plane1 = BasePlane(doc, "XY")
6222: stepName = "doc.ProfileSets.Add"
6223: ps2 = doc.ProfileSets.Add()
6224: stepName = "ps2.Profiles.Add"
6225: profile3 = ps2.Profiles.Add(plane1)
6226: stepName = "profile3.Lines2d.AddBy2Points"
6227: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6228: stepName = "profile3.Lines2d.AddBy2Points"
6229: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6230: stepName = "profile3.Lines2d.AddBy2Points"
6231: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6232: stepName = "profile3.Lines2d.AddBy2Points"
6233: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6234: stepName = "profile3.Relations2d.AddKeypoint"
6235: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6236: stepName = "profile3.Relations2d.AddKeypoint"
6237: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6238: stepName = "profile3.Relations2d.AddKeypoint"
6239: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6240: stepName = "profile3.Relations2d.AddKeypoint"
6241: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6242: stepName = "profile3.Relations2d.AddFix"
6243: profile3.Relations2d.AddFix(line4)
6244: stepName = "profile3.Relations2d.AddFix"
6245: profile3.Relations2d.AddFix(line6)
6246: stepName = "profile3.Dimensions.Constraint"
6247: profile3.Dimensions.Constraint = False
6248: stepName = "profile3.Dimensions.AddLength"
6249: dimension8 = profile3.Dimensions.AddLength(line4)
6250: stepName = "profile3.Dimensions.AddLength"
6251: dimension9 = profile3.Dimensions.AddLength(line5)
6252: stepName = "profile3.End"
6253: validation10 = profile3.[End](12)
6254: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6255: stepName = "profile3.Visible"
6256: profile3.Visible = False
6257: stepName = "doc.SetGlobalParameter"
6258: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6259: stepName = "doc.SetGlobalParameter"
6260: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6261: stepName = "doc.SetGlobalParameter"
6262: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6263: stepName = "helpers.BodyVolume"
6264: volume11 = BodyVolume(doc)
6265: stepName = "doc.Models.AddBaseTab"
6266: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6267: stepName = "helpers.CheckFeature"
6268: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6269: stepName = "helpers.EdgeAt"
6270: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
6271: stepName = "helpers.BodyVolume"
6272: volume14 = BodyVolume(doc)
6273: stepName = "model.Rounds.Add"
6274: array100 = TypedArray("Edge", New Object() {edge12})
6275: array101 = TypedArray("Double", New Object() {0.003})
6276: round13 = model.Rounds.Add(1, array100, array101)
6277: stepName = "helpers.CheckFeature"
6278: CheckFeature(doc, round13, volume14, "change", "model.Rounds.Add", False)
            Case "S07b"
6280: stepName = "helpers.BasePlane"
6281: plane1 = BasePlane(doc, "XY")
6282: stepName = "doc.ProfileSets.Add"
6283: ps2 = doc.ProfileSets.Add()
6284: stepName = "ps2.Profiles.Add"
6285: profile3 = ps2.Profiles.Add(plane1)
6286: stepName = "profile3.Lines2d.AddBy2Points"
6287: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6288: stepName = "profile3.Lines2d.AddBy2Points"
6289: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6290: stepName = "profile3.Lines2d.AddBy2Points"
6291: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6292: stepName = "profile3.Lines2d.AddBy2Points"
6293: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6294: stepName = "profile3.Relations2d.AddKeypoint"
6295: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6296: stepName = "profile3.Relations2d.AddKeypoint"
6297: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6298: stepName = "profile3.Relations2d.AddKeypoint"
6299: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6300: stepName = "profile3.Relations2d.AddKeypoint"
6301: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6302: stepName = "profile3.Relations2d.AddFix"
6303: profile3.Relations2d.AddFix(line4)
6304: stepName = "profile3.Relations2d.AddFix"
6305: profile3.Relations2d.AddFix(line6)
6306: stepName = "profile3.Dimensions.Constraint"
6307: profile3.Dimensions.Constraint = False
6308: stepName = "profile3.Dimensions.AddLength"
6309: dimension8 = profile3.Dimensions.AddLength(line4)
6310: stepName = "profile3.Dimensions.AddLength"
6311: dimension9 = profile3.Dimensions.AddLength(line5)
6312: stepName = "profile3.End"
6313: validation10 = profile3.[End](12)
6314: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6315: stepName = "profile3.Visible"
6316: profile3.Visible = False
6317: stepName = "doc.SetGlobalParameter"
6318: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6319: stepName = "doc.SetGlobalParameter"
6320: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6321: stepName = "doc.SetGlobalParameter"
6322: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6323: stepName = "helpers.BodyVolume"
6324: volume11 = BodyVolume(doc)
6325: stepName = "doc.Models.AddBaseTab"
6326: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6327: stepName = "helpers.CheckFeature"
6328: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6329: stepName = "helpers.EdgeAt"
6330: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
6331: stepName = "helpers.BodyVolume"
6332: volume14 = BodyVolume(doc)
6333: stepName = "model.Rounds.Add"
6334: array102 = TypedArray("Edge", New Object() {edge12})
6335: array103 = TypedArray("Double", New Object() {0.005})
6336: round13 = model.Rounds.Add(1, array102, array103)
6337: stepName = "helpers.CheckFeature"
6338: CheckFeature(doc, round13, volume14, "change", "model.Rounds.Add", False)
            Case "S07c"
6340: stepName = "helpers.BasePlane"
6341: plane1 = BasePlane(doc, "XY")
6342: stepName = "doc.ProfileSets.Add"
6343: ps2 = doc.ProfileSets.Add()
6344: stepName = "ps2.Profiles.Add"
6345: profile3 = ps2.Profiles.Add(plane1)
6346: stepName = "profile3.Lines2d.AddBy2Points"
6347: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6348: stepName = "profile3.Lines2d.AddBy2Points"
6349: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6350: stepName = "profile3.Lines2d.AddBy2Points"
6351: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6352: stepName = "profile3.Lines2d.AddBy2Points"
6353: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6354: stepName = "profile3.Relations2d.AddKeypoint"
6355: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6356: stepName = "profile3.Relations2d.AddKeypoint"
6357: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6358: stepName = "profile3.Relations2d.AddKeypoint"
6359: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6360: stepName = "profile3.Relations2d.AddKeypoint"
6361: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6362: stepName = "profile3.Relations2d.AddFix"
6363: profile3.Relations2d.AddFix(line4)
6364: stepName = "profile3.Relations2d.AddFix"
6365: profile3.Relations2d.AddFix(line6)
6366: stepName = "profile3.Dimensions.Constraint"
6367: profile3.Dimensions.Constraint = False
6368: stepName = "profile3.Dimensions.AddLength"
6369: dimension8 = profile3.Dimensions.AddLength(line4)
6370: stepName = "profile3.Dimensions.AddLength"
6371: dimension9 = profile3.Dimensions.AddLength(line5)
6372: stepName = "profile3.End"
6373: validation10 = profile3.[End](12)
6374: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6375: stepName = "profile3.Visible"
6376: profile3.Visible = False
6377: stepName = "doc.SetGlobalParameter"
6378: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6379: stepName = "doc.SetGlobalParameter"
6380: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6381: stepName = "doc.SetGlobalParameter"
6382: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6383: stepName = "helpers.BodyVolume"
6384: volume11 = BodyVolume(doc)
6385: stepName = "doc.Models.AddBaseTab"
6386: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6387: stepName = "helpers.CheckFeature"
6388: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6389: stepName = "helpers.EdgeAt"
6390: edge12 = EdgeAt(model, 0.0, 0.0, 0.001, 2)
6391: stepName = "helpers.EdgeAt"
6392: edge13 = EdgeAt(model, 0.1, 0.0, 0.001, 2)
6393: stepName = "helpers.EdgeAt"
6394: edge14 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
6395: stepName = "helpers.EdgeAt"
6396: edge15 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
6397: stepName = "helpers.BodyVolume"
6398: volume17 = BodyVolume(doc)
6399: stepName = "model.Rounds.Add"
6400: array104 = TypedArray("Edge", New Object() {edge12, edge13, edge14, edge15})
6401: array105 = TypedArray("Double", New Object() {0.003, 0.003, 0.003, 0.003})
6402: round16 = model.Rounds.Add(4, array104, array105)
6403: stepName = "helpers.CheckFeature"
6404: CheckFeature(doc, round16, volume17, "change", "model.Rounds.Add", False)
            Case "S13a"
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
6455: stepName = "helpers.FaceAt"
6456: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
6457: stepName = "doc.RefPlanes.AddParallelByDistance"
6458: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
6459: stepName = "doc.ProfileSets.Add"
6460: ps14 = doc.ProfileSets.Add()
6461: stepName = "ps14.Profiles.Add"
6462: profile15 = ps14.Profiles.Add(plane13)
6463: stepName = "profile15.Holes2d.Add"
6464: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
6465: stepName = "profile15.End"
6466: validation17 = profile15.[End](1)
6467: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
6468: stepName = "profile15.Visible"
6469: profile15.Visible = False
6470: stepName = "doc.HoleDataCollection.Add"
6471: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
6472: stepName = "helpers.BodyVolume"
6473: volume20 = BodyVolume(doc)
6474: stepName = "model.Holes.AddThroughAll"
6475: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
6476: stepName = "helpers.CheckFeature"
6477: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
            Case "S13b"
6479: stepName = "helpers.BasePlane"
6480: plane1 = BasePlane(doc, "XY")
6481: stepName = "doc.ProfileSets.Add"
6482: ps2 = doc.ProfileSets.Add()
6483: stepName = "ps2.Profiles.Add"
6484: profile3 = ps2.Profiles.Add(plane1)
6485: stepName = "profile3.Lines2d.AddBy2Points"
6486: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6487: stepName = "profile3.Lines2d.AddBy2Points"
6488: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6489: stepName = "profile3.Lines2d.AddBy2Points"
6490: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6491: stepName = "profile3.Lines2d.AddBy2Points"
6492: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6493: stepName = "profile3.Relations2d.AddKeypoint"
6494: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6495: stepName = "profile3.Relations2d.AddKeypoint"
6496: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6497: stepName = "profile3.Relations2d.AddKeypoint"
6498: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6499: stepName = "profile3.Relations2d.AddKeypoint"
6500: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6501: stepName = "profile3.Relations2d.AddFix"
6502: profile3.Relations2d.AddFix(line4)
6503: stepName = "profile3.Relations2d.AddFix"
6504: profile3.Relations2d.AddFix(line6)
6505: stepName = "profile3.Dimensions.Constraint"
6506: profile3.Dimensions.Constraint = False
6507: stepName = "profile3.Dimensions.AddLength"
6508: dimension8 = profile3.Dimensions.AddLength(line4)
6509: stepName = "profile3.Dimensions.AddLength"
6510: dimension9 = profile3.Dimensions.AddLength(line5)
6511: stepName = "profile3.End"
6512: validation10 = profile3.[End](12)
6513: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6514: stepName = "profile3.Visible"
6515: profile3.Visible = False
6516: stepName = "doc.SetGlobalParameter"
6517: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6518: stepName = "doc.SetGlobalParameter"
6519: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6520: stepName = "doc.SetGlobalParameter"
6521: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6522: stepName = "helpers.BodyVolume"
6523: volume11 = BodyVolume(doc)
6524: stepName = "doc.Models.AddBaseTab"
6525: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6526: stepName = "helpers.CheckFeature"
6527: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6528: stepName = "helpers.FaceAt"
6529: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
6530: stepName = "doc.RefPlanes.AddParallelByDistance"
6531: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
6532: stepName = "doc.ProfileSets.Add"
6533: ps14 = doc.ProfileSets.Add()
6534: stepName = "ps14.Profiles.Add"
6535: profile15 = ps14.Profiles.Add(plane13)
6536: stepName = "profile15.Holes2d.Add"
6537: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
6538: stepName = "profile15.End"
6539: validation17 = profile15.[End](1)
6540: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
6541: stepName = "profile15.Visible"
6542: profile15.Visible = False
6543: stepName = "doc.HoleDataCollection.Add"
6544: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
6545: stepName = "helpers.BodyVolume"
6546: volume20 = BodyVolume(doc)
6547: stepName = "model.Holes.AddThroughAll"
6548: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
6549: stepName = "helpers.CheckFeature"
6550: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
6551: stepName = "helpers.BasePlane"
6552: plane21 = BasePlane(doc, "XY")
6553: stepName = "helpers.BodyVolume"
6554: volume23 = BodyVolume(doc)
6555: stepName = "model.Patterns.AddByRectangular"
6556: array106 = TypedArray("Hole", New Object() {hole19})
6557: pattern22 = model.Patterns.AddByRectangular(1, array106, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
6558: stepName = "helpers.CheckFeature"
6559: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
            Case "S13c"
6561: stepName = "helpers.BasePlane"
6562: plane1 = BasePlane(doc, "XY")
6563: stepName = "doc.ProfileSets.Add"
6564: ps2 = doc.ProfileSets.Add()
6565: stepName = "ps2.Profiles.Add"
6566: profile3 = ps2.Profiles.Add(plane1)
6567: stepName = "profile3.Lines2d.AddBy2Points"
6568: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6569: stepName = "profile3.Lines2d.AddBy2Points"
6570: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6571: stepName = "profile3.Lines2d.AddBy2Points"
6572: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6573: stepName = "profile3.Lines2d.AddBy2Points"
6574: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6575: stepName = "profile3.Relations2d.AddKeypoint"
6576: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6577: stepName = "profile3.Relations2d.AddKeypoint"
6578: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6579: stepName = "profile3.Relations2d.AddKeypoint"
6580: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6581: stepName = "profile3.Relations2d.AddKeypoint"
6582: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6583: stepName = "profile3.Relations2d.AddFix"
6584: profile3.Relations2d.AddFix(line4)
6585: stepName = "profile3.Relations2d.AddFix"
6586: profile3.Relations2d.AddFix(line6)
6587: stepName = "profile3.Dimensions.Constraint"
6588: profile3.Dimensions.Constraint = False
6589: stepName = "profile3.Dimensions.AddLength"
6590: dimension8 = profile3.Dimensions.AddLength(line4)
6591: stepName = "profile3.Dimensions.AddLength"
6592: dimension9 = profile3.Dimensions.AddLength(line5)
6593: stepName = "profile3.End"
6594: validation10 = profile3.[End](12)
6595: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6596: stepName = "profile3.Visible"
6597: profile3.Visible = False
6598: stepName = "doc.SetGlobalParameter"
6599: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6600: stepName = "doc.SetGlobalParameter"
6601: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6602: stepName = "doc.SetGlobalParameter"
6603: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6604: stepName = "helpers.BodyVolume"
6605: volume11 = BodyVolume(doc)
6606: stepName = "doc.Models.AddBaseTab"
6607: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6608: stepName = "helpers.CheckFeature"
6609: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6610: stepName = "helpers.FaceAt"
6611: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
6612: stepName = "doc.RefPlanes.AddParallelByDistance"
6613: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
6614: stepName = "doc.ProfileSets.Add"
6615: ps14 = doc.ProfileSets.Add()
6616: stepName = "ps14.Profiles.Add"
6617: profile15 = ps14.Profiles.Add(plane13)
6618: stepName = "profile15.Holes2d.Add"
6619: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
6620: stepName = "profile15.End"
6621: validation17 = profile15.[End](1)
6622: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
6623: stepName = "profile15.Visible"
6624: profile15.Visible = False
6625: stepName = "doc.HoleDataCollection.Add"
6626: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
6627: stepName = "helpers.BodyVolume"
6628: volume20 = BodyVolume(doc)
6629: stepName = "model.Holes.AddThroughAll"
6630: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
6631: stepName = "helpers.CheckFeature"
6632: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
6633: stepName = "helpers.BasePlane"
6634: plane21 = BasePlane(doc, "XY")
6635: stepName = "helpers.BodyVolume"
6636: volume23 = BodyVolume(doc)
6637: stepName = "model.Patterns.AddByRectangular"
6638: array107 = TypedArray("Hole", New Object() {hole19})
6639: pattern22 = model.Patterns.AddByRectangular(1, array107, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
6640: stepName = "helpers.CheckFeature"
6641: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
6642: stepName = "helpers.BasePlane"
6643: plane24 = BasePlane(doc, "YZ")
6644: stepName = "doc.RefPlanes.AddParallelByDistance"
6645: plane25 = doc.RefPlanes.AddParallelByDistance(plane24, 0.05, PlaneSide(plane24, 0, 2))
6646: stepName = "helpers.BasePlane"
6647: plane26 = BasePlane(doc, "YZ")
6648: stepName = "doc.RefPlanes.AddParallelByDistance"
6649: plane27 = doc.RefPlanes.AddParallelByDistance(plane26, 0.05, PlaneSide(plane26, 0, 2))
6650: stepName = "helpers.BodyVolume"
6651: volume29 = BodyVolume(doc)
6652: stepName = "model.MirrorCopies.Add"
6653: array108 = TypedArray("Object", New Object() {hole19, pattern22})
6654: mirror28 = model.MirrorCopies.Add(plane27, 2, array108)
6655: stepName = "helpers.CheckFeature"
6656: CheckFeature(doc, mirror28, volume29, "change", "model.MirrorCopies.Add", False)
            Case "S13d"
6658: stepName = "helpers.BasePlane"
6659: plane1 = BasePlane(doc, "XY")
6660: stepName = "doc.ProfileSets.Add"
6661: ps2 = doc.ProfileSets.Add()
6662: stepName = "ps2.Profiles.Add"
6663: profile3 = ps2.Profiles.Add(plane1)
6664: stepName = "profile3.Lines2d.AddBy2Points"
6665: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6666: stepName = "profile3.Lines2d.AddBy2Points"
6667: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6668: stepName = "profile3.Lines2d.AddBy2Points"
6669: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6670: stepName = "profile3.Lines2d.AddBy2Points"
6671: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6672: stepName = "profile3.Relations2d.AddKeypoint"
6673: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6674: stepName = "profile3.Relations2d.AddKeypoint"
6675: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6676: stepName = "profile3.Relations2d.AddKeypoint"
6677: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6678: stepName = "profile3.Relations2d.AddKeypoint"
6679: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6680: stepName = "profile3.Relations2d.AddFix"
6681: profile3.Relations2d.AddFix(line4)
6682: stepName = "profile3.Relations2d.AddFix"
6683: profile3.Relations2d.AddFix(line6)
6684: stepName = "profile3.Dimensions.Constraint"
6685: profile3.Dimensions.Constraint = False
6686: stepName = "profile3.Dimensions.AddLength"
6687: dimension8 = profile3.Dimensions.AddLength(line4)
6688: stepName = "profile3.Dimensions.AddLength"
6689: dimension9 = profile3.Dimensions.AddLength(line5)
6690: stepName = "profile3.End"
6691: validation10 = profile3.[End](12)
6692: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6693: stepName = "profile3.Visible"
6694: profile3.Visible = False
6695: stepName = "doc.SetGlobalParameter"
6696: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6697: stepName = "doc.SetGlobalParameter"
6698: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6699: stepName = "doc.SetGlobalParameter"
6700: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6701: stepName = "helpers.BodyVolume"
6702: volume11 = BodyVolume(doc)
6703: stepName = "doc.Models.AddBaseTab"
6704: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6705: stepName = "helpers.CheckFeature"
6706: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6707: stepName = "helpers.FaceAt"
6708: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
6709: stepName = "doc.RefPlanes.AddParallelByDistance"
6710: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
6711: stepName = "doc.ProfileSets.Add"
6712: ps14 = doc.ProfileSets.Add()
6713: stepName = "ps14.Profiles.Add"
6714: profile15 = ps14.Profiles.Add(plane13)
6715: stepName = "profile15.Holes2d.Add"
6716: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
6717: stepName = "profile15.End"
6718: validation17 = profile15.[End](1)
6719: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
6720: stepName = "profile15.Visible"
6721: profile15.Visible = False
6722: stepName = "doc.HoleDataCollection.Add"
6723: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
6724: stepName = "helpers.BodyVolume"
6725: volume20 = BodyVolume(doc)
6726: stepName = "model.Holes.AddThroughAll"
6727: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
6728: stepName = "helpers.CheckFeature"
6729: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
6730: stepName = "helpers.BasePlane"
6731: plane21 = BasePlane(doc, "XY")
6732: stepName = "helpers.BodyVolume"
6733: volume23 = BodyVolume(doc)
6734: stepName = "model.Patterns.AddByRectangular"
6735: array109 = TypedArray("Hole", New Object() {hole19})
6736: pattern22 = model.Patterns.AddByRectangular(1, array109, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
6737: stepName = "helpers.CheckFeature"
6738: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
6739: stepName = "helpers.BasePlane"
6740: plane24 = BasePlane(doc, "YZ")
6741: stepName = "doc.RefPlanes.AddParallelByDistance"
6742: plane25 = doc.RefPlanes.AddParallelByDistance(plane24, 0.05, PlaneSide(plane24, 0, 2))
6743: stepName = "helpers.BasePlane"
6744: plane26 = BasePlane(doc, "YZ")
6745: stepName = "doc.RefPlanes.AddParallelByDistance"
6746: plane27 = doc.RefPlanes.AddParallelByDistance(plane26, 0.05, PlaneSide(plane26, 0, 2))
6747: stepName = "helpers.BodyVolume"
6748: volume29 = BodyVolume(doc)
6749: stepName = "model.MirrorCopies.Add"
6750: array110 = TypedArray("Object", New Object() {hole19, pattern22})
6751: mirror28 = model.MirrorCopies.Add(plane27, 2, array110)
6752: stepName = "helpers.CheckFeature"
6753: CheckFeature(doc, mirror28, volume29, "change", "model.MirrorCopies.Add", False)
6754: stepName = "helpers.MakeFlatPattern"
6755: MakeFlatPattern(doc, model)
            Case "A01a"
6757: stepName = "helpers.Dependency"
6758: filename1 = Dependency("P01a")
6759: stepName = "doc.Occurrences.AddByFilename"
6760: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6761: stepName = "helpers.ClearInitialRelations"
6762: ClearInitialRelations(occurrence2)
6763: stepName = "occurrence2.PutTransform"
6764: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6765: stepName = "doc.Relations3d.AddGround"
6766: ground3 = doc.Relations3d.AddGround(occurrence2)
6767: stepName = "helpers.Dependency"
6768: filename4 = Dependency("P02a")
6769: stepName = "doc.Occurrences.AddByFilename"
6770: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6771: stepName = "helpers.ClearInitialRelations"
6772: ClearInitialRelations(occurrence5)
6773: stepName = "occurrence5.PutTransform"
6774: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6775: stepName = "helpers.CheckAssembly"
6776: CheckAssembly(doc, 2, 1, 0)
            Case "A01b"
6778: stepName = "helpers.Dependency"
6779: filename1 = Dependency("P01a")
6780: stepName = "doc.Occurrences.AddByFilename"
6781: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6782: stepName = "helpers.ClearInitialRelations"
6783: ClearInitialRelations(occurrence2)
6784: stepName = "occurrence2.PutTransform"
6785: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6786: stepName = "doc.Relations3d.AddGround"
6787: ground3 = doc.Relations3d.AddGround(occurrence2)
6788: stepName = "helpers.Dependency"
6789: filename4 = Dependency("P02a")
6790: stepName = "doc.Occurrences.AddByFilename"
6791: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6792: stepName = "helpers.ClearInitialRelations"
6793: ClearInitialRelations(occurrence5)
6794: stepName = "occurrence5.PutTransform"
6795: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6796: stepName = "ground3.Delete"
6797: ground3.Delete()
6798: stepName = "helpers.CheckAssembly"
6799: CheckAssembly(doc, 2, 0, 0)
            Case "A01c"
6801: stepName = "helpers.Dependency"
6802: filename1 = Dependency("P01a")
6803: stepName = "doc.Occurrences.AddByFilename"
6804: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6805: stepName = "helpers.ClearInitialRelations"
6806: ClearInitialRelations(occurrence2)
6807: stepName = "occurrence2.PutTransform"
6808: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6809: stepName = "doc.Relations3d.AddGround"
6810: ground3 = doc.Relations3d.AddGround(occurrence2)
6811: stepName = "helpers.Dependency"
6812: filename4 = Dependency("P02a")
6813: stepName = "doc.Occurrences.AddByFilename"
6814: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6815: stepName = "helpers.ClearInitialRelations"
6816: ClearInitialRelations(occurrence5)
6817: stepName = "occurrence5.PutTransform"
6818: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6819: stepName = "doc.Relations3d.AddGround"
6820: ground6 = doc.Relations3d.AddGround(occurrence5)
6821: stepName = "helpers.CheckAssembly"
6822: CheckAssembly(doc, 2, 2, 0)
            Case "A01d"
6824: stepName = "helpers.Dependency"
6825: filename1 = Dependency("P01a")
6826: stepName = "doc.Occurrences.AddByFilename"
6827: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6828: stepName = "helpers.ClearInitialRelations"
6829: ClearInitialRelations(occurrence2)
6830: stepName = "occurrence2.PutTransform"
6831: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6832: stepName = "doc.Relations3d.AddGround"
6833: ground3 = doc.Relations3d.AddGround(occurrence2)
6834: stepName = "helpers.Dependency"
6835: filename4 = Dependency("P02a")
6836: stepName = "doc.Occurrences.AddByFilename"
6837: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6838: stepName = "helpers.ClearInitialRelations"
6839: ClearInitialRelations(occurrence5)
6840: stepName = "occurrence5.PutTransform"
6841: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6842: stepName = "occurrence5.Visible"
6843: occurrence5.Visible = False
6844: stepName = "helpers.CheckAssembly"
6845: CheckAssembly(doc, 2, 1, 0)
            Case "A01e"
6847: stepName = "helpers.Dependency"
6848: filename1 = Dependency("P01a")
6849: stepName = "doc.Occurrences.AddByFilename"
6850: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6851: stepName = "helpers.ClearInitialRelations"
6852: ClearInitialRelations(occurrence2)
6853: stepName = "occurrence2.PutTransform"
6854: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6855: stepName = "doc.Relations3d.AddGround"
6856: ground3 = doc.Relations3d.AddGround(occurrence2)
6857: stepName = "helpers.Dependency"
6858: filename4 = Dependency("P02a")
6859: stepName = "doc.Occurrences.AddByFilename"
6860: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6861: stepName = "helpers.ClearInitialRelations"
6862: ClearInitialRelations(occurrence5)
6863: stepName = "occurrence5.PutTransform"
6864: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6865: stepName = "helpers.SuppressOccurrence"
6866: SuppressOccurrence(occurrence5, True)
6867: stepName = "helpers.CheckAssembly"
6868: CheckAssembly(doc, 1, 1, 0)
            Case "A02a"
6870: stepName = "helpers.Dependency"
6871: filename1 = Dependency("P01a")
6872: stepName = "doc.Occurrences.AddByFilename"
6873: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6874: stepName = "helpers.ClearInitialRelations"
6875: ClearInitialRelations(occurrence2)
6876: stepName = "occurrence2.PutTransform"
6877: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6878: stepName = "doc.Relations3d.AddGround"
6879: ground3 = doc.Relations3d.AddGround(occurrence2)
6880: stepName = "helpers.Dependency"
6881: filename4 = Dependency("P02a")
6882: stepName = "doc.Occurrences.AddByFilename"
6883: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6884: stepName = "helpers.ClearInitialRelations"
6885: ClearInitialRelations(occurrence5)
6886: stepName = "occurrence5.PutTransform"
6887: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6888: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6889: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6890: stepName = "helpers.FaceAt"
6891: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
6892: stepName = "doc.CreateReference"
6893: reference8 = doc.CreateReference(occurrence5, face7)
6894: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6895: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6896: stepName = "helpers.FaceAt"
6897: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
6898: stepName = "doc.CreateReference"
6899: reference11 = doc.CreateReference(occurrence2, face10)
6900: stepName = "doc.Relations3d.AddPlanar"
6901: array111 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
6902: array112 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
6903: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array111, array112)
6904: stepName = "relation12.FixedOffset"
6905: relation12.FixedOffset = True
6906: stepName = "relation12.Offset"
6907: relation12.Offset = 0.0
6908: stepName = "relation12.NormalsAligned"
6909: relation12.NormalsAligned = False
6910: stepName = "helpers.CheckJoint"
6911: CheckJoint(relation12, "planar", 0.0, 0.0, False)
6912: stepName = "helpers.CheckAssembly"
6913: CheckAssembly(doc, 2, 2, 1)
            Case "A02b"
6915: stepName = "helpers.Dependency"
6916: filename1 = Dependency("P01a")
6917: stepName = "doc.Occurrences.AddByFilename"
6918: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6919: stepName = "helpers.ClearInitialRelations"
6920: ClearInitialRelations(occurrence2)
6921: stepName = "occurrence2.PutTransform"
6922: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6923: stepName = "doc.Relations3d.AddGround"
6924: ground3 = doc.Relations3d.AddGround(occurrence2)
6925: stepName = "helpers.Dependency"
6926: filename4 = Dependency("P02a")
6927: stepName = "doc.Occurrences.AddByFilename"
6928: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6929: stepName = "helpers.ClearInitialRelations"
6930: ClearInitialRelations(occurrence5)
6931: stepName = "occurrence5.PutTransform"
6932: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6933: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6934: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6935: stepName = "helpers.FaceAt"
6936: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
6937: stepName = "doc.CreateReference"
6938: reference8 = doc.CreateReference(occurrence5, face7)
6939: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6940: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6941: stepName = "helpers.FaceAt"
6942: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
6943: stepName = "doc.CreateReference"
6944: reference11 = doc.CreateReference(occurrence2, face10)
6945: stepName = "doc.Relations3d.AddPlanar"
6946: array113 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
6947: array114 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
6948: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array113, array114)
6949: stepName = "relation12.FixedOffset"
6950: relation12.FixedOffset = True
6951: stepName = "relation12.Offset"
6952: relation12.Offset = 0.005
6953: stepName = "relation12.NormalsAligned"
6954: relation12.NormalsAligned = False
6955: stepName = "helpers.CheckJoint"
6956: CheckJoint(relation12, "planar", 0.005, 0.0, False)
6957: stepName = "helpers.CheckAssembly"
6958: CheckAssembly(doc, 2, 2, 1)
            Case "A03a"
6960: stepName = "helpers.Dependency"
6961: filename1 = Dependency("P01a")
6962: stepName = "doc.Occurrences.AddByFilename"
6963: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6964: stepName = "helpers.ClearInitialRelations"
6965: ClearInitialRelations(occurrence2)
6966: stepName = "occurrence2.PutTransform"
6967: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6968: stepName = "doc.Relations3d.AddGround"
6969: ground3 = doc.Relations3d.AddGround(occurrence2)
6970: stepName = "helpers.Dependency"
6971: filename4 = Dependency("P02a")
6972: stepName = "doc.Occurrences.AddByFilename"
6973: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6974: stepName = "helpers.ClearInitialRelations"
6975: ClearInitialRelations(occurrence5)
6976: stepName = "occurrence5.PutTransform"
6977: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6978: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6979: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6980: stepName = "helpers.FaceAt"
6981: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
6982: stepName = "doc.CreateReference"
6983: reference8 = doc.CreateReference(occurrence5, face7)
6984: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6985: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6986: stepName = "helpers.FaceAt"
6987: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
6988: stepName = "doc.CreateReference"
6989: reference11 = doc.CreateReference(occurrence2, face10)
6990: stepName = "doc.Relations3d.AddPlanar"
6991: array115 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
6992: array116 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
6993: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array115, array116)
6994: stepName = "relation12.FixedOffset"
6995: relation12.FixedOffset = True
6996: stepName = "relation12.Offset"
6997: relation12.Offset = 0.0
6998: stepName = "relation12.NormalsAligned"
6999: relation12.NormalsAligned = True
7000: stepName = "helpers.CheckJoint"
7001: CheckJoint(relation12, "planar", 0.0, 0.0, True)
7002: stepName = "helpers.CheckAssembly"
7003: CheckAssembly(doc, 2, 2, 1)
            Case "A03b"
7005: stepName = "helpers.Dependency"
7006: filename1 = Dependency("P01a")
7007: stepName = "doc.Occurrences.AddByFilename"
7008: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7009: stepName = "helpers.ClearInitialRelations"
7010: ClearInitialRelations(occurrence2)
7011: stepName = "occurrence2.PutTransform"
7012: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7013: stepName = "doc.Relations3d.AddGround"
7014: ground3 = doc.Relations3d.AddGround(occurrence2)
7015: stepName = "helpers.Dependency"
7016: filename4 = Dependency("P02a")
7017: stepName = "doc.Occurrences.AddByFilename"
7018: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7019: stepName = "helpers.ClearInitialRelations"
7020: ClearInitialRelations(occurrence5)
7021: stepName = "occurrence5.PutTransform"
7022: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7023: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7024: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7025: stepName = "helpers.FaceAt"
7026: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
7027: stepName = "doc.CreateReference"
7028: reference8 = doc.CreateReference(occurrence5, face7)
7029: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7030: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7031: stepName = "helpers.FaceAt"
7032: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
7033: stepName = "doc.CreateReference"
7034: reference11 = doc.CreateReference(occurrence2, face10)
7035: stepName = "doc.Relations3d.AddPlanar"
7036: array117 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
7037: array118 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
7038: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array117, array118)
7039: stepName = "relation12.FixedOffset"
7040: relation12.FixedOffset = True
7041: stepName = "relation12.Offset"
7042: relation12.Offset = 0.005
7043: stepName = "relation12.NormalsAligned"
7044: relation12.NormalsAligned = True
7045: stepName = "helpers.CheckJoint"
7046: CheckJoint(relation12, "planar", 0.005, 0.0, True)
7047: stepName = "helpers.CheckAssembly"
7048: CheckAssembly(doc, 2, 2, 1)
            Case "A04a"
7050: stepName = "helpers.Dependency"
7051: filename1 = Dependency("P01a")
7052: stepName = "doc.Occurrences.AddByFilename"
7053: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7054: stepName = "helpers.ClearInitialRelations"
7055: ClearInitialRelations(occurrence2)
7056: stepName = "occurrence2.PutTransform"
7057: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7058: stepName = "doc.Relations3d.AddGround"
7059: ground3 = doc.Relations3d.AddGround(occurrence2)
7060: stepName = "helpers.Dependency"
7061: filename4 = Dependency("P02a")
7062: stepName = "doc.Occurrences.AddByFilename"
7063: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7064: stepName = "helpers.ClearInitialRelations"
7065: ClearInitialRelations(occurrence5)
7066: stepName = "occurrence5.PutTransform"
7067: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7068: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7069: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
7070: stepName = "helpers.FaceAt"
7071: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
7072: stepName = "doc.CreateReference"
7073: reference8 = doc.CreateReference(occurrence2, face7)
7074: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7075: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
7076: stepName = "helpers.FaceAt"
7077: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
7078: stepName = "doc.CreateReference"
7079: reference11 = doc.CreateReference(occurrence5, face10)
7080: stepName = "doc.Relations3d.AddAngular"
7081: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, occurrence2, occurrence5, 0.5235987755982988, True, True, True)
7082: stepName = "helpers.CheckJoint"
7083: CheckJoint(relation12, "angular", 0.0, 0.5235987755982988, False)
7084: stepName = "helpers.CheckAssembly"
7085: CheckAssembly(doc, 2, 2, 1)
            Case "A04b"
7087: stepName = "helpers.Dependency"
7088: filename1 = Dependency("P01a")
7089: stepName = "doc.Occurrences.AddByFilename"
7090: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7091: stepName = "helpers.ClearInitialRelations"
7092: ClearInitialRelations(occurrence2)
7093: stepName = "occurrence2.PutTransform"
7094: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7095: stepName = "doc.Relations3d.AddGround"
7096: ground3 = doc.Relations3d.AddGround(occurrence2)
7097: stepName = "helpers.Dependency"
7098: filename4 = Dependency("P02a")
7099: stepName = "doc.Occurrences.AddByFilename"
7100: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7101: stepName = "helpers.ClearInitialRelations"
7102: ClearInitialRelations(occurrence5)
7103: stepName = "occurrence5.PutTransform"
7104: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7105: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7106: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
7107: stepName = "helpers.FaceAt"
7108: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
7109: stepName = "doc.CreateReference"
7110: reference8 = doc.CreateReference(occurrence2, face7)
7111: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7112: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
7113: stepName = "helpers.FaceAt"
7114: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
7115: stepName = "doc.CreateReference"
7116: reference11 = doc.CreateReference(occurrence5, face10)
7117: stepName = "doc.Relations3d.AddAngular"
7118: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, occurrence2, occurrence5, 0.7853981633974483, True, True, True)
7119: stepName = "helpers.CheckJoint"
7120: CheckJoint(relation12, "angular", 0.0, 0.7853981633974483, False)
7121: stepName = "helpers.CheckAssembly"
7122: CheckAssembly(doc, 2, 2, 1)
            Case "A05a"
7124: stepName = "helpers.Dependency"
7125: filename1 = Dependency("P03a")
7126: stepName = "doc.Occurrences.AddByFilename"
7127: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7128: stepName = "helpers.ClearInitialRelations"
7129: ClearInitialRelations(occurrence2)
7130: stepName = "occurrence2.PutTransform"
7131: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7132: stepName = "doc.Relations3d.AddGround"
7133: ground3 = doc.Relations3d.AddGround(occurrence2)
7134: stepName = "helpers.Dependency"
7135: filename4 = Dependency("P16a")
7136: stepName = "doc.Occurrences.AddByFilename"
7137: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7138: stepName = "helpers.ClearInitialRelations"
7139: ClearInitialRelations(occurrence5)
7140: stepName = "occurrence5.PutTransform"
7141: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7142: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7143: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7144: stepName = "helpers.CurvedEdgeAt"
7145: edge7 = CurvedEdgeAt(componentmodel6, 0.0025, 0.0, 0.0, 0, 1, 0)
7146: stepName = "doc.CreateReference"
7147: reference8 = doc.CreateReference(occurrence5, edge7)
7148: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7149: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7150: stepName = "helpers.CurvedEdgeAt"
7151: edge10 = CurvedEdgeAt(componentmodel9, 0.0025, 0.0, 0.01, 0, 1, 0)
7152: stepName = "doc.CreateReference"
7153: reference11 = doc.CreateReference(occurrence2, edge10)
7154: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7155: componentmodel12 = occurrence5.OccurrenceDocument.Models.Item(1)
7156: stepName = "helpers.FaceAt"
7157: face13 = FaceAt(componentmodel12, 0.0025, 0.0, 0.0, 1, 0, 0)
7158: stepName = "doc.CreateReference"
7159: reference14 = doc.CreateReference(occurrence5, face13)
7160: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7161: componentmodel15 = occurrence2.OccurrenceDocument.Models.Item(1)
7162: stepName = "helpers.FaceAt"
7163: face16 = FaceAt(componentmodel15, 0.0025, 0.0, 0.01, -1, 0, 0)
7164: stepName = "doc.CreateReference"
7165: reference17 = doc.CreateReference(occurrence2, face16)
7166: stepName = "doc.Relations3d.AddAxial"
7167: axial18 = doc.Relations3d.AddAxial(reference14, reference17, False)
7168: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7169: componentmodel19 = occurrence5.OccurrenceDocument.Models.Item(1)
7170: stepName = "helpers.FaceAt"
7171: face20 = FaceAt(componentmodel19, 0.0025, 0.0, 0.0, 0, 0, -1)
7172: stepName = "doc.CreateReference"
7173: reference21 = doc.CreateReference(occurrence5, face20)
7174: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7175: componentmodel22 = occurrence2.OccurrenceDocument.Models.Item(1)
7176: stepName = "helpers.FaceAt"
7177: face23 = FaceAt(componentmodel22, 0.0025, 0.0, 0.01, 0, 0, 1)
7178: stepName = "doc.CreateReference"
7179: reference24 = doc.CreateReference(occurrence2, face23)
7180: stepName = "doc.Relations3d.AddPlanar"
7181: array119 = TypedArray("Double", New Object() {0.0025, 0.0, 0.0})
7182: array120 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
7183: relation25 = doc.Relations3d.AddPlanar(reference21, reference24, False, array119, array120)
7184: stepName = "relation25.FixedOffset"
7185: relation25.FixedOffset = True
7186: stepName = "relation25.Offset"
7187: relation25.Offset = 0.0
7188: stepName = "relation25.NormalsAligned"
7189: relation25.NormalsAligned = False
7190: stepName = "helpers.CheckJoint"
7191: CheckJoint(axial18, "axial", 0.0, 0.0, False)
7192: stepName = "helpers.CheckJoint"
7193: CheckJoint(relation25, "planar", 0.0, 0.0, False)
7194: stepName = "helpers.CheckAssembly"
7195: CheckAssembly(doc, 2, 3, 2)
            Case "A05b"
7197: stepName = "helpers.Dependency"
7198: filename1 = Dependency("P03a")
7199: stepName = "doc.Occurrences.AddByFilename"
7200: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7201: stepName = "helpers.ClearInitialRelations"
7202: ClearInitialRelations(occurrence2)
7203: stepName = "occurrence2.PutTransform"
7204: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7205: stepName = "doc.Relations3d.AddGround"
7206: ground3 = doc.Relations3d.AddGround(occurrence2)
7207: stepName = "helpers.Dependency"
7208: filename4 = Dependency("P16a")
7209: stepName = "doc.Occurrences.AddByFilename"
7210: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7211: stepName = "helpers.ClearInitialRelations"
7212: ClearInitialRelations(occurrence5)
7213: stepName = "occurrence5.PutTransform"
7214: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7215: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7216: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7217: stepName = "helpers.CurvedEdgeAt"
7218: edge7 = CurvedEdgeAt(componentmodel6, 0.0025, 0.0, 0.0, 0, 1, 0)
7219: stepName = "doc.CreateReference"
7220: reference8 = doc.CreateReference(occurrence5, edge7)
7221: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7222: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7223: stepName = "helpers.CurvedEdgeAt"
7224: edge10 = CurvedEdgeAt(componentmodel9, 0.0025, 0.0, 0.01, 0, 1, 0)
7225: stepName = "doc.CreateReference"
7226: reference11 = doc.CreateReference(occurrence2, edge10)
7227: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7228: componentmodel12 = occurrence5.OccurrenceDocument.Models.Item(1)
7229: stepName = "helpers.FaceAt"
7230: face13 = FaceAt(componentmodel12, 0.0025, 0.0, 0.0, 1, 0, 0)
7231: stepName = "doc.CreateReference"
7232: reference14 = doc.CreateReference(occurrence5, face13)
7233: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7234: componentmodel15 = occurrence2.OccurrenceDocument.Models.Item(1)
7235: stepName = "helpers.FaceAt"
7236: face16 = FaceAt(componentmodel15, 0.0025, 0.0, 0.01, -1, 0, 0)
7237: stepName = "doc.CreateReference"
7238: reference17 = doc.CreateReference(occurrence2, face16)
7239: stepName = "doc.Relations3d.AddAxial"
7240: axial18 = doc.Relations3d.AddAxial(reference14, reference17, False)
7241: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7242: componentmodel19 = occurrence5.OccurrenceDocument.Models.Item(1)
7243: stepName = "helpers.FaceAt"
7244: face20 = FaceAt(componentmodel19, 0.0025, 0.0, 0.0, 0, 0, -1)
7245: stepName = "doc.CreateReference"
7246: reference21 = doc.CreateReference(occurrence5, face20)
7247: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7248: componentmodel22 = occurrence2.OccurrenceDocument.Models.Item(1)
7249: stepName = "helpers.FaceAt"
7250: face23 = FaceAt(componentmodel22, 0.0025, 0.0, 0.01, 0, 0, 1)
7251: stepName = "doc.CreateReference"
7252: reference24 = doc.CreateReference(occurrence2, face23)
7253: stepName = "doc.Relations3d.AddPlanar"
7254: array121 = TypedArray("Double", New Object() {0.0025, 0.0, 0.0})
7255: array122 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
7256: relation25 = doc.Relations3d.AddPlanar(reference21, reference24, False, array121, array122)
7257: stepName = "relation25.FixedOffset"
7258: relation25.FixedOffset = True
7259: stepName = "relation25.Offset"
7260: relation25.Offset = 0.002
7261: stepName = "relation25.NormalsAligned"
7262: relation25.NormalsAligned = False
7263: stepName = "helpers.CheckJoint"
7264: CheckJoint(axial18, "axial", 0.0, 0.0, False)
7265: stepName = "helpers.CheckJoint"
7266: CheckJoint(relation25, "planar", 0.002, 0.0, False)
7267: stepName = "helpers.CheckAssembly"
7268: CheckAssembly(doc, 2, 3, 2)
            Case "A06a"
7270: stepName = "helpers.Dependency"
7271: filename1 = Dependency("P01a")
7272: stepName = "doc.Occurrences.AddByFilename"
7273: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7274: stepName = "helpers.ClearInitialRelations"
7275: ClearInitialRelations(occurrence2)
7276: stepName = "occurrence2.PutTransform"
7277: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7278: stepName = "doc.Relations3d.AddGround"
7279: ground3 = doc.Relations3d.AddGround(occurrence2)
7280: stepName = "helpers.Dependency"
7281: filename4 = Dependency("P16a")
7282: stepName = "doc.Occurrences.AddByFilename"
7283: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7284: stepName = "helpers.ClearInitialRelations"
7285: ClearInitialRelations(occurrence5)
7286: stepName = "occurrence5.PutTransform"
7287: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7288: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7289: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7290: stepName = "helpers.FaceAt"
7291: face7 = FaceAt(componentmodel6, 0.0025, 0.0, 0.01, 1, 0, 0)
7292: stepName = "doc.CreateReference"
7293: reference8 = doc.CreateReference(occurrence5, face7)
7294: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7295: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7296: stepName = "helpers.FaceAt"
7297: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
7298: stepName = "doc.CreateReference"
7299: reference11 = doc.CreateReference(occurrence2, face10)
7300: stepName = "doc.Relations3d.AddTangent"
7301: array123 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
7302: array124 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
7303: relation12 = doc.Relations3d.AddTangent(reference8, reference11, array123, array124, 0.0, True)
7304: stepName = "helpers.CheckJoint"
7305: CheckJoint(relation12, "tangent", 0.0, 0.0, False)
7306: stepName = "helpers.CheckAssembly"
7307: CheckAssembly(doc, 2, 2, 1)
            Case "A06b"
7309: stepName = "helpers.Dependency"
7310: filename1 = Dependency("P01a")
7311: stepName = "doc.Occurrences.AddByFilename"
7312: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7313: stepName = "helpers.ClearInitialRelations"
7314: ClearInitialRelations(occurrence2)
7315: stepName = "occurrence2.PutTransform"
7316: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7317: stepName = "doc.Relations3d.AddGround"
7318: ground3 = doc.Relations3d.AddGround(occurrence2)
7319: stepName = "helpers.Dependency"
7320: filename4 = Dependency("P16a")
7321: stepName = "doc.Occurrences.AddByFilename"
7322: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7323: stepName = "helpers.ClearInitialRelations"
7324: ClearInitialRelations(occurrence5)
7325: stepName = "occurrence5.PutTransform"
7326: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7327: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7328: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7329: stepName = "helpers.FaceAt"
7330: face7 = FaceAt(componentmodel6, 0.0025, 0.0, 0.01, 1, 0, 0)
7331: stepName = "doc.CreateReference"
7332: reference8 = doc.CreateReference(occurrence5, face7)
7333: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7334: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7335: stepName = "helpers.FaceAt"
7336: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
7337: stepName = "doc.CreateReference"
7338: reference11 = doc.CreateReference(occurrence2, face10)
7339: stepName = "doc.Relations3d.AddTangent"
7340: array125 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
7341: array126 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
7342: relation12 = doc.Relations3d.AddTangent(reference8, reference11, array125, array126, 0.0, False)
7343: stepName = "helpers.CheckJoint"
7344: CheckJoint(relation12, "tangent", 0.0, 0.0, False)
7345: stepName = "helpers.CheckAssembly"
7346: CheckAssembly(doc, 2, 2, 1)
            Case "A07a"
7348: stepName = "helpers.Dependency"
7349: filename1 = Dependency("P01a")
7350: stepName = "doc.Occurrences.AddByFilename"
7351: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7352: stepName = "helpers.ClearInitialRelations"
7353: ClearInitialRelations(occurrence2)
7354: stepName = "occurrence2.PutTransform"
7355: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7356: stepName = "doc.Relations3d.AddGround"
7357: ground3 = doc.Relations3d.AddGround(occurrence2)
7358: stepName = "helpers.Dependency"
7359: filename4 = Dependency("P02a")
7360: stepName = "doc.Occurrences.AddByFilename"
7361: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7362: stepName = "helpers.ClearInitialRelations"
7363: ClearInitialRelations(occurrence5)
7364: stepName = "occurrence5.PutTransform"
7365: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7366: stepName = "helpers.CheckAssembly"
7367: CheckAssembly(doc, 2, 1, 0)
            Case "A07b"
7369: stepName = "helpers.Dependency"
7370: filename1 = Dependency("P01a")
7371: stepName = "doc.Occurrences.AddByFilename"
7372: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7373: stepName = "helpers.ClearInitialRelations"
7374: ClearInitialRelations(occurrence2)
7375: stepName = "occurrence2.PutTransform"
7376: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7377: stepName = "doc.Relations3d.AddGround"
7378: ground3 = doc.Relations3d.AddGround(occurrence2)
7379: stepName = "helpers.Dependency"
7380: filename4 = Dependency("P02a")
7381: stepName = "doc.Occurrences.AddByFilename"
7382: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7383: stepName = "helpers.ClearInitialRelations"
7384: ClearInitialRelations(occurrence5)
7385: stepName = "occurrence5.PutTransform"
7386: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7387: stepName = "helpers.CheckAssembly"
7388: CheckAssembly(doc, 2, 1, 0)
            Case "A08a"
7390: stepName = "helpers.Dependency"
7391: filename1 = Dependency("P01a")
7392: stepName = "doc.Occurrences.AddByFilename"
7393: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7394: stepName = "helpers.ClearInitialRelations"
7395: ClearInitialRelations(occurrence2)
7396: stepName = "occurrence2.PutTransform"
7397: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7398: stepName = "doc.Relations3d.AddGround"
7399: ground3 = doc.Relations3d.AddGround(occurrence2)
7400: stepName = "helpers.Dependency"
7401: filename4 = Dependency("P02a")
7402: stepName = "doc.Occurrences.AddByFilename"
7403: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7404: stepName = "helpers.ClearInitialRelations"
7405: ClearInitialRelations(occurrence5)
7406: stepName = "occurrence5.PutTransform"
7407: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7408: stepName = "helpers.AssemblyState"
7409: array127 = TypedArray("Occurrence", New Object() {occurrence5})
7410: AssemblyState(doc, array127, "second", "master", True)
7411: stepName = "helpers.CheckAssembly"
7412: CheckAssembly(doc, 2, 1, 0)
            Case "A08b"
7414: stepName = "helpers.Dependency"
7415: filename1 = Dependency("P01a")
7416: stepName = "doc.Occurrences.AddByFilename"
7417: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7418: stepName = "helpers.ClearInitialRelations"
7419: ClearInitialRelations(occurrence2)
7420: stepName = "occurrence2.PutTransform"
7421: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7422: stepName = "doc.Relations3d.AddGround"
7423: ground3 = doc.Relations3d.AddGround(occurrence2)
7424: stepName = "helpers.Dependency"
7425: filename4 = Dependency("P02a")
7426: stepName = "doc.Occurrences.AddByFilename"
7427: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7428: stepName = "helpers.ClearInitialRelations"
7429: ClearInitialRelations(occurrence5)
7430: stepName = "occurrence5.PutTransform"
7431: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7432: stepName = "helpers.AssemblyState"
7433: array128 = TypedArray("Occurrence", New Object() {occurrence5})
7434: AssemblyState(doc, array128, "second", "second", True)
7435: stepName = "helpers.CheckAssembly"
7436: CheckAssembly(doc, 1, 1, 0)
            Case "A09a"
7438: stepName = "helpers.Dependency"
7439: filename1 = Dependency("P01a")
7440: stepName = "doc.Occurrences.AddByFilename"
7441: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7442: stepName = "helpers.ClearInitialRelations"
7443: ClearInitialRelations(occurrence2)
7444: stepName = "occurrence2.PutTransform"
7445: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7446: stepName = "doc.Relations3d.AddGround"
7447: ground3 = doc.Relations3d.AddGround(occurrence2)
7448: stepName = "helpers.Dependency"
7449: filename4 = Dependency("P02a")
7450: stepName = "doc.Occurrences.AddByFilename"
7451: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7452: stepName = "helpers.ClearInitialRelations"
7453: ClearInitialRelations(occurrence5)
7454: stepName = "occurrence5.PutTransform"
7455: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7456: stepName = "helpers.AssemblyState"
7457: array129 = TypedArray("Occurrence", New Object() {occurrence5})
7458: AssemblyState(doc, array129, "View1", "Default", False)
7459: stepName = "helpers.CheckAssembly"
7460: CheckAssembly(doc, 2, 1, 0)
            Case "A09b"
7462: stepName = "helpers.Dependency"
7463: filename1 = Dependency("P01a")
7464: stepName = "doc.Occurrences.AddByFilename"
7465: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7466: stepName = "helpers.ClearInitialRelations"
7467: ClearInitialRelations(occurrence2)
7468: stepName = "occurrence2.PutTransform"
7469: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7470: stepName = "doc.Relations3d.AddGround"
7471: ground3 = doc.Relations3d.AddGround(occurrence2)
7472: stepName = "helpers.Dependency"
7473: filename4 = Dependency("P02a")
7474: stepName = "doc.Occurrences.AddByFilename"
7475: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7476: stepName = "helpers.ClearInitialRelations"
7477: ClearInitialRelations(occurrence5)
7478: stepName = "occurrence5.PutTransform"
7479: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7480: stepName = "helpers.AssemblyState"
7481: array130 = TypedArray("Occurrence", New Object() {occurrence5})
7482: AssemblyState(doc, array130, "View1", "View1", False)
7483: stepName = "helpers.CheckAssembly"
7484: CheckAssembly(doc, 2, 1, 0)
            Case "A10a"
7486: stepName = "helpers.Dependency"
7487: filename1 = Dependency("P01a")
7488: stepName = "doc.Occurrences.AddByFilename"
7489: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7490: stepName = "helpers.ClearInitialRelations"
7491: ClearInitialRelations(occurrence2)
7492: stepName = "occurrence2.PutTransform"
7493: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7494: stepName = "doc.Relations3d.AddGround"
7495: ground3 = doc.Relations3d.AddGround(occurrence2)
7496: stepName = "helpers.Dependency"
7497: filename4 = Dependency("P02a")
7498: stepName = "doc.Occurrences.AddByFilename"
7499: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7500: stepName = "helpers.ClearInitialRelations"
7501: ClearInitialRelations(occurrence5)
7502: stepName = "occurrence5.PutTransform"
7503: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7504: stepName = "helpers.ApplyAppearance"
7505: ApplyAppearance(doc, occurrence2, "blue", "occurrence")
7506: stepName = "helpers.CheckAssembly"
7507: CheckAssembly(doc, 2, 1, 0)
            Case "A10b"
7509: stepName = "helpers.Dependency"
7510: filename1 = Dependency("P01a")
7511: stepName = "doc.Occurrences.AddByFilename"
7512: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7513: stepName = "helpers.ClearInitialRelations"
7514: ClearInitialRelations(occurrence2)
7515: stepName = "occurrence2.PutTransform"
7516: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7517: stepName = "doc.Relations3d.AddGround"
7518: ground3 = doc.Relations3d.AddGround(occurrence2)
7519: stepName = "helpers.Dependency"
7520: filename4 = Dependency("P02a")
7521: stepName = "doc.Occurrences.AddByFilename"
7522: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7523: stepName = "helpers.ClearInitialRelations"
7524: ClearInitialRelations(occurrence5)
7525: stepName = "occurrence5.PutTransform"
7526: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7527: stepName = "helpers.ApplyAppearance"
7528: ApplyAppearance(doc, occurrence2, "green", "occurrence")
7529: stepName = "helpers.CheckAssembly"
7530: CheckAssembly(doc, 2, 1, 0)
            Case "S08a"
7532: stepName = "helpers.BasePlane"
7533: plane1 = BasePlane(doc, "XZ")
7534: stepName = "doc.ProfileSets.Add"
7535: ps2 = doc.ProfileSets.Add()
7536: stepName = "ps2.Profiles.Add"
7537: profile3 = ps2.Profiles.Add(plane1)
7538: stepName = "profile3.Lines2d.AddBy2Points"
7539: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
7540: stepName = "profile3.Dimensions.Constraint"
7541: profile3.Dimensions.Constraint = False
7542: stepName = "profile3.Dimensions.AddLength"
7543: dimension5 = profile3.Dimensions.AddLength(line4)
7544: stepName = "profile3.Lines2d.AddBy2Points"
7545: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.03, 0), Coordinate(profile3, 0.05, 0.0, 0.03, 1))
7546: stepName = "profile3.Dimensions.Constraint"
7547: profile3.Dimensions.Constraint = False
7548: stepName = "profile3.Dimensions.AddLength"
7549: dimension7 = profile3.Dimensions.AddLength(line6)
7550: stepName = "profile3.Relations2d.AddKeypoint"
7551: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
7552: stepName = "profile3.Relations2d.AddFix"
7553: profile3.Relations2d.AddFix(line4)
7554: stepName = "profile3.End"
7555: validation8 = profile3.[End](12)
7556: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
7557: stepName = "profile3.Visible"
7558: profile3.Visible = False
7559: stepName = "doc.SetGlobalParameter"
7560: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7561: stepName = "doc.SetGlobalParameter"
7562: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7563: stepName = "doc.SetGlobalParameter"
7564: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7565: stepName = "helpers.BodyVolume"
7566: volume9 = BodyVolume(doc)
7567: stepName = "doc.Models.AddBaseContourFlange"
7568: model = InvokeTyped(doc.Models, "Models", "AddBaseContourFlange", New Object() {profile3, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igFinite"), ApiConstant("FeaturePropertyConstants", "igLeft"), 0.04, 0.001, 0.44, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7569: stepName = "helpers.CheckFeature"
7570: CheckFeature(doc, model, volume9, "add", "doc.Models.AddBaseContourFlange", True)
7571: stepName = "doc.Models.Item"
7572: model = doc.Models.Item(1)
7573: stepName = "helpers.CheckContourBase"
7574: CheckContourBase(doc, model, 0.05, 0.03, 0.04, 0.002, 0.001)
            Case "S08b"
7576: stepName = "helpers.BasePlane"
7577: plane1 = BasePlane(doc, "XZ")
7578: stepName = "doc.ProfileSets.Add"
7579: ps2 = doc.ProfileSets.Add()
7580: stepName = "ps2.Profiles.Add"
7581: profile3 = ps2.Profiles.Add(plane1)
7582: stepName = "profile3.Lines2d.AddBy2Points"
7583: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
7584: stepName = "profile3.Dimensions.Constraint"
7585: profile3.Dimensions.Constraint = False
7586: stepName = "profile3.Dimensions.AddLength"
7587: dimension5 = profile3.Dimensions.AddLength(line4)
7588: stepName = "profile3.Lines2d.AddBy2Points"
7589: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.03, 0), Coordinate(profile3, 0.05, 0.0, 0.03, 1))
7590: stepName = "profile3.Dimensions.Constraint"
7591: profile3.Dimensions.Constraint = False
7592: stepName = "profile3.Dimensions.AddLength"
7593: dimension7 = profile3.Dimensions.AddLength(line6)
7594: stepName = "profile3.Relations2d.AddKeypoint"
7595: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
7596: stepName = "profile3.Relations2d.AddFix"
7597: profile3.Relations2d.AddFix(line4)
7598: stepName = "profile3.End"
7599: validation8 = profile3.[End](12)
7600: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
7601: stepName = "profile3.Visible"
7602: profile3.Visible = False
7603: stepName = "doc.SetGlobalParameter"
7604: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7605: stepName = "doc.SetGlobalParameter"
7606: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7607: stepName = "doc.SetGlobalParameter"
7608: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7609: stepName = "helpers.BodyVolume"
7610: volume9 = BodyVolume(doc)
7611: stepName = "doc.Models.AddBaseContourFlange"
7612: model = InvokeTyped(doc.Models, "Models", "AddBaseContourFlange", New Object() {profile3, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igFinite"), ApiConstant("FeaturePropertyConstants", "igLeft"), 0.05, 0.001, 0.44, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7613: stepName = "helpers.CheckFeature"
7614: CheckFeature(doc, model, volume9, "add", "doc.Models.AddBaseContourFlange", True)
7615: stepName = "doc.Models.Item"
7616: model = doc.Models.Item(1)
7617: stepName = "helpers.CheckContourBase"
7618: CheckContourBase(doc, model, 0.05, 0.03, 0.05, 0.002, 0.001)
            Case "S11a"
7620: stepName = "helpers.BasePlane"
7621: plane1 = BasePlane(doc, "XY")
7622: stepName = "doc.ProfileSets.Add"
7623: ps2 = doc.ProfileSets.Add()
7624: stepName = "ps2.Profiles.Add"
7625: profile3 = ps2.Profiles.Add(plane1)
7626: stepName = "profile3.Lines2d.AddBy2Points"
7627: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7628: stepName = "profile3.Lines2d.AddBy2Points"
7629: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7630: stepName = "profile3.Lines2d.AddBy2Points"
7631: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7632: stepName = "profile3.Lines2d.AddBy2Points"
7633: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7634: stepName = "profile3.Relations2d.AddKeypoint"
7635: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7636: stepName = "profile3.Relations2d.AddKeypoint"
7637: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7638: stepName = "profile3.Relations2d.AddKeypoint"
7639: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7640: stepName = "profile3.Relations2d.AddKeypoint"
7641: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7642: stepName = "profile3.Relations2d.AddFix"
7643: profile3.Relations2d.AddFix(line4)
7644: stepName = "profile3.Relations2d.AddFix"
7645: profile3.Relations2d.AddFix(line6)
7646: stepName = "profile3.Dimensions.Constraint"
7647: profile3.Dimensions.Constraint = False
7648: stepName = "profile3.Dimensions.AddLength"
7649: dimension8 = profile3.Dimensions.AddLength(line4)
7650: stepName = "profile3.Dimensions.AddLength"
7651: dimension9 = profile3.Dimensions.AddLength(line5)
7652: stepName = "profile3.End"
7653: validation10 = profile3.[End](12)
7654: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7655: stepName = "profile3.Visible"
7656: profile3.Visible = False
7657: stepName = "doc.SetGlobalParameter"
7658: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7659: stepName = "doc.SetGlobalParameter"
7660: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7661: stepName = "doc.SetGlobalParameter"
7662: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7663: stepName = "helpers.BodyVolume"
7664: volume11 = BodyVolume(doc)
7665: stepName = "doc.Models.AddBaseTab"
7666: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7667: stepName = "helpers.CheckFeature"
7668: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7669: stepName = "helpers.EdgeAt"
7670: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
7671: stepName = "helpers.FlangeDiagnostic"
7672: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
7673: stepName = "helpers.BodyVolume"
7674: volume15 = BodyVolume(doc)
7675: stepName = "model.MultiEdgeFlanges.Add"
7676: array131 = TypedArray("Object", New Object() {edge12})
7677: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array131, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7678: stepName = "helpers.CheckFeature"
7679: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
7680: stepName = "helpers.FaceAt"
7681: face17 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
7682: stepName = "helpers.BendFace"
7683: bend18 = BendFace(model)
7684: stepName = "helpers.BodyVolume"
7685: volume19 = BodyVolume(doc)
7686: stepName = "model.Unbends.Add"
7687: unbend16 = InvokeTyped(model.Unbends, "Unbends", "Add", New Object() {face17, bend18})
7688: stepName = "helpers.CheckFeature"
7689: CheckFeature(doc, unbend16, volume19, "change", "model.Unbends.Add", False)
            Case "S11b"
7691: stepName = "helpers.BasePlane"
7692: plane1 = BasePlane(doc, "XY")
7693: stepName = "doc.ProfileSets.Add"
7694: ps2 = doc.ProfileSets.Add()
7695: stepName = "ps2.Profiles.Add"
7696: profile3 = ps2.Profiles.Add(plane1)
7697: stepName = "profile3.Lines2d.AddBy2Points"
7698: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7699: stepName = "profile3.Lines2d.AddBy2Points"
7700: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7701: stepName = "profile3.Lines2d.AddBy2Points"
7702: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7703: stepName = "profile3.Lines2d.AddBy2Points"
7704: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7705: stepName = "profile3.Relations2d.AddKeypoint"
7706: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7707: stepName = "profile3.Relations2d.AddKeypoint"
7708: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7709: stepName = "profile3.Relations2d.AddKeypoint"
7710: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7711: stepName = "profile3.Relations2d.AddKeypoint"
7712: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7713: stepName = "profile3.Relations2d.AddFix"
7714: profile3.Relations2d.AddFix(line4)
7715: stepName = "profile3.Relations2d.AddFix"
7716: profile3.Relations2d.AddFix(line6)
7717: stepName = "profile3.Dimensions.Constraint"
7718: profile3.Dimensions.Constraint = False
7719: stepName = "profile3.Dimensions.AddLength"
7720: dimension8 = profile3.Dimensions.AddLength(line4)
7721: stepName = "profile3.Dimensions.AddLength"
7722: dimension9 = profile3.Dimensions.AddLength(line5)
7723: stepName = "profile3.End"
7724: validation10 = profile3.[End](12)
7725: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7726: stepName = "profile3.Visible"
7727: profile3.Visible = False
7728: stepName = "doc.SetGlobalParameter"
7729: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7730: stepName = "doc.SetGlobalParameter"
7731: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7732: stepName = "doc.SetGlobalParameter"
7733: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7734: stepName = "helpers.BodyVolume"
7735: volume11 = BodyVolume(doc)
7736: stepName = "doc.Models.AddBaseTab"
7737: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7738: stepName = "helpers.CheckFeature"
7739: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7740: stepName = "helpers.EdgeAt"
7741: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
7742: stepName = "helpers.FlangeDiagnostic"
7743: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
7744: stepName = "helpers.BodyVolume"
7745: volume15 = BodyVolume(doc)
7746: stepName = "model.MultiEdgeFlanges.Add"
7747: array132 = TypedArray("Object", New Object() {edge12})
7748: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array132, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7749: stepName = "helpers.CheckFeature"
7750: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
7751: stepName = "helpers.FaceAt"
7752: face17 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
7753: stepName = "helpers.BendFace"
7754: bend18 = BendFace(model)
7755: stepName = "helpers.BodyVolume"
7756: volume19 = BodyVolume(doc)
7757: stepName = "model.Unbends.Add"
7758: unbend16 = InvokeTyped(model.Unbends, "Unbends", "Add", New Object() {face17, bend18})
7759: stepName = "helpers.CheckFeature"
7760: CheckFeature(doc, unbend16, volume19, "change", "model.Unbends.Add", False)
7761: stepName = "helpers.FlatBendFace"
7762: bend21 = FlatBendFace(model, 0.002)
7763: stepName = "helpers.BodyVolume"
7764: volume22 = BodyVolume(doc)
7765: stepName = "model.Rebends.Add"
7766: rebend20 = InvokeTyped(model.Rebends, "Rebends", "Add", New Object() {bend21})
7767: stepName = "helpers.CheckFeature"
7768: CheckFeature(doc, rebend20, volume22, "change", "model.Rebends.Add", False)
            Case "S12a"
7770: stepName = "helpers.BasePlane"
7771: plane1 = BasePlane(doc, "XY")
7772: stepName = "doc.ProfileSets.Add"
7773: ps2 = doc.ProfileSets.Add()
7774: stepName = "ps2.Profiles.Add"
7775: profile3 = ps2.Profiles.Add(plane1)
7776: stepName = "profile3.Lines2d.AddBy2Points"
7777: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7778: stepName = "profile3.Lines2d.AddBy2Points"
7779: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7780: stepName = "profile3.Lines2d.AddBy2Points"
7781: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7782: stepName = "profile3.Lines2d.AddBy2Points"
7783: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7784: stepName = "profile3.Relations2d.AddKeypoint"
7785: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7786: stepName = "profile3.Relations2d.AddKeypoint"
7787: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7788: stepName = "profile3.Relations2d.AddKeypoint"
7789: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7790: stepName = "profile3.Relations2d.AddKeypoint"
7791: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7792: stepName = "profile3.Relations2d.AddFix"
7793: profile3.Relations2d.AddFix(line4)
7794: stepName = "profile3.Relations2d.AddFix"
7795: profile3.Relations2d.AddFix(line6)
7796: stepName = "profile3.Dimensions.Constraint"
7797: profile3.Dimensions.Constraint = False
7798: stepName = "profile3.Dimensions.AddLength"
7799: dimension8 = profile3.Dimensions.AddLength(line4)
7800: stepName = "profile3.Dimensions.AddLength"
7801: dimension9 = profile3.Dimensions.AddLength(line5)
7802: stepName = "profile3.End"
7803: validation10 = profile3.[End](12)
7804: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7805: stepName = "profile3.Visible"
7806: profile3.Visible = False
7807: stepName = "doc.SetGlobalParameter"
7808: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7809: stepName = "doc.SetGlobalParameter"
7810: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7811: stepName = "doc.SetGlobalParameter"
7812: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7813: stepName = "helpers.BodyVolume"
7814: volume11 = BodyVolume(doc)
7815: stepName = "doc.Models.AddBaseTab"
7816: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7817: stepName = "helpers.CheckFeature"
7818: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7819: stepName = "helpers.EdgeAt"
7820: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
7821: stepName = "helpers.FlangeDiagnostic"
7822: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
7823: stepName = "helpers.BodyVolume"
7824: volume15 = BodyVolume(doc)
7825: stepName = "model.MultiEdgeFlanges.Add"
7826: array133 = TypedArray("Object", New Object() {edge12})
7827: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array133, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7828: stepName = "helpers.CheckFeature"
7829: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
7830: stepName = "helpers.FaceAt"
7831: face17 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
7832: stepName = "helpers.BendFace"
7833: bend18 = BendFace(model)
7834: stepName = "helpers.BodyVolume"
7835: volume19 = BodyVolume(doc)
7836: stepName = "model.Unbends.Add"
7837: unbend16 = InvokeTyped(model.Unbends, "Unbends", "Add", New Object() {face17, bend18})
7838: stepName = "helpers.CheckFeature"
7839: CheckFeature(doc, unbend16, volume19, "change", "model.Unbends.Add", False)
7840: stepName = "helpers.FaceAt"
7841: face20 = FaceAt(model, 0.05, 0.055, 0.002, 0, 0, 1)
7842: stepName = "doc.RefPlanes.AddParallelByDistance"
7843: plane21 = doc.RefPlanes.AddParallelByDistance(face20, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7844: stepName = "doc.ProfileSets.Add"
7845: ps22 = doc.ProfileSets.Add()
7846: stepName = "ps22.Profiles.Add"
7847: profile23 = ps22.Profiles.Add(plane21)
7848: stepName = "profile23.Lines2d.AddBy2Points"
7849: line24 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.04, 0.05, 0.002, 0), Coordinate(profile23, 0.04, 0.05, 0.002, 1), Coordinate(profile23, 0.06, 0.05, 0.002, 0), Coordinate(profile23, 0.06, 0.05, 0.002, 1))
7850: stepName = "profile23.Lines2d.AddBy2Points"
7851: line25 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.06, 0.05, 0.002, 0), Coordinate(profile23, 0.06, 0.05, 0.002, 1), Coordinate(profile23, 0.06, 0.066, 0.002, 0), Coordinate(profile23, 0.06, 0.066, 0.002, 1))
7852: stepName = "profile23.Lines2d.AddBy2Points"
7853: line26 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.06, 0.066, 0.002, 0), Coordinate(profile23, 0.06, 0.066, 0.002, 1), Coordinate(profile23, 0.04, 0.066, 0.002, 0), Coordinate(profile23, 0.04, 0.066, 0.002, 1))
7854: stepName = "profile23.Lines2d.AddBy2Points"
7855: line27 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.04, 0.066, 0.002, 0), Coordinate(profile23, 0.04, 0.066, 0.002, 1), Coordinate(profile23, 0.04, 0.05, 0.002, 0), Coordinate(profile23, 0.04, 0.05, 0.002, 1))
7856: stepName = "profile23.Relations2d.AddKeypoint"
7857: profile23.Relations2d.AddKeypoint(line24, 1, line25, 0)
7858: stepName = "profile23.Relations2d.AddKeypoint"
7859: profile23.Relations2d.AddKeypoint(line25, 1, line26, 0)
7860: stepName = "profile23.Relations2d.AddKeypoint"
7861: profile23.Relations2d.AddKeypoint(line26, 1, line27, 0)
7862: stepName = "profile23.Relations2d.AddKeypoint"
7863: profile23.Relations2d.AddKeypoint(line27, 1, line24, 0)
7864: stepName = "profile23.Relations2d.AddFix"
7865: profile23.Relations2d.AddFix(line24)
7866: stepName = "profile23.Relations2d.AddFix"
7867: profile23.Relations2d.AddFix(line26)
7868: stepName = "profile23.Dimensions.Constraint"
7869: profile23.Dimensions.Constraint = False
7870: stepName = "profile23.Dimensions.AddLength"
7871: dimension28 = profile23.Dimensions.AddLength(line24)
7872: stepName = "profile23.Dimensions.AddLength"
7873: dimension29 = profile23.Dimensions.AddLength(line25)
7874: stepName = "profile23.End"
7875: validation30 = profile23.[End](12)
7876: If CInt(validation30) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation30))
7877: stepName = "profile23.Visible"
7878: profile23.Visible = False
7879: stepName = "helpers.BodyVolume"
7880: volume32 = BodyVolume(doc)
7881: stepName = "model.ExtrudedCutouts.AddThroughAll"
7882: feature31 = model.ExtrudedCutouts.AddThroughAll(profile23, 1, PlaneSide(plane21, 2, 1))
7883: stepName = "helpers.CheckFeature"
7884: CheckFeature(doc, feature31, volume32, "change", "model.ExtrudedCutouts.AddThroughAll", False)
7885: stepName = "helpers.FlatBendFace"
7886: bend34 = FlatBendFace(model, 0.002)
7887: stepName = "helpers.BodyVolume"
7888: volume35 = BodyVolume(doc)
7889: stepName = "model.Rebends.Add"
7890: rebend33 = InvokeTyped(model.Rebends, "Rebends", "Add", New Object() {bend34})
7891: stepName = "helpers.CheckFeature"
7892: CheckFeature(doc, rebend33, volume35, "change", "model.Rebends.Add", False)
            Case "S14a"
7894: stepName = "helpers.BasePlane"
7895: plane1 = BasePlane(doc, "XY")
7896: stepName = "doc.ProfileSets.Add"
7897: ps2 = doc.ProfileSets.Add()
7898: stepName = "ps2.Profiles.Add"
7899: profile3 = ps2.Profiles.Add(plane1)
7900: stepName = "profile3.Lines2d.AddBy2Points"
7901: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7902: stepName = "profile3.Lines2d.AddBy2Points"
7903: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7904: stepName = "profile3.Lines2d.AddBy2Points"
7905: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7906: stepName = "profile3.Lines2d.AddBy2Points"
7907: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7908: stepName = "profile3.Relations2d.AddKeypoint"
7909: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7910: stepName = "profile3.Relations2d.AddKeypoint"
7911: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7912: stepName = "profile3.Relations2d.AddKeypoint"
7913: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7914: stepName = "profile3.Relations2d.AddKeypoint"
7915: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7916: stepName = "profile3.Relations2d.AddFix"
7917: profile3.Relations2d.AddFix(line4)
7918: stepName = "profile3.Relations2d.AddFix"
7919: profile3.Relations2d.AddFix(line6)
7920: stepName = "profile3.Dimensions.Constraint"
7921: profile3.Dimensions.Constraint = False
7922: stepName = "profile3.Dimensions.AddLength"
7923: dimension8 = profile3.Dimensions.AddLength(line4)
7924: stepName = "profile3.Dimensions.AddLength"
7925: dimension9 = profile3.Dimensions.AddLength(line5)
7926: stepName = "profile3.End"
7927: validation10 = profile3.[End](12)
7928: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7929: stepName = "profile3.Visible"
7930: profile3.Visible = False
7931: stepName = "doc.SetGlobalParameter"
7932: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7933: stepName = "doc.SetGlobalParameter"
7934: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7935: stepName = "doc.SetGlobalParameter"
7936: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7937: stepName = "helpers.BodyVolume"
7938: volume11 = BodyVolume(doc)
7939: stepName = "doc.Models.AddBaseTab"
7940: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7941: stepName = "helpers.CheckFeature"
7942: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7943: stepName = "helpers.EdgeAt"
7944: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
7945: stepName = "helpers.FlangeDiagnostic"
7946: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
7947: stepName = "helpers.BodyVolume"
7948: volume15 = BodyVolume(doc)
7949: stepName = "model.MultiEdgeFlanges.Add"
7950: array134 = TypedArray("Object", New Object() {edge12})
7951: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array134, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7952: stepName = "helpers.CheckFeature"
7953: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
7954: stepName = "helpers.BasePlane"
7955: plane16 = BasePlane(doc, "XZ")
7956: stepName = "doc.RefPlanes.AddParallelByDistance"
7957: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 1, 2))
7958: stepName = "helpers.BasePlane"
7959: plane18 = BasePlane(doc, "XZ")
7960: stepName = "doc.RefPlanes.AddParallelByDistance"
7961: plane19 = doc.RefPlanes.AddParallelByDistance(plane18, 0.03, PlaneSide(plane18, 1, 2))
7962: stepName = "helpers.BodyVolume"
7963: volume21 = BodyVolume(doc)
7964: stepName = "model.MirrorCopies.Add"
7965: array135 = TypedArray("MultiEdgeFlange", New Object() {flange14})
7966: mirror20 = model.MirrorCopies.Add(plane19, 1, array135)
7967: stepName = "helpers.CheckFeature"
7968: CheckFeature(doc, mirror20, volume21, "change", "model.MirrorCopies.Add", False)
            Case "S15a"
7970: stepName = "helpers.BasePlane"
7971: plane1 = BasePlane(doc, "XY")
7972: stepName = "doc.ProfileSets.Add"
7973: ps2 = doc.ProfileSets.Add()
7974: stepName = "ps2.Profiles.Add"
7975: profile3 = ps2.Profiles.Add(plane1)
7976: stepName = "profile3.Lines2d.AddBy2Points"
7977: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7978: stepName = "profile3.Lines2d.AddBy2Points"
7979: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7980: stepName = "profile3.Lines2d.AddBy2Points"
7981: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7982: stepName = "profile3.Lines2d.AddBy2Points"
7983: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7984: stepName = "profile3.Relations2d.AddKeypoint"
7985: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7986: stepName = "profile3.Relations2d.AddKeypoint"
7987: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7988: stepName = "profile3.Relations2d.AddKeypoint"
7989: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7990: stepName = "profile3.Relations2d.AddKeypoint"
7991: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7992: stepName = "profile3.Relations2d.AddFix"
7993: profile3.Relations2d.AddFix(line4)
7994: stepName = "profile3.Relations2d.AddFix"
7995: profile3.Relations2d.AddFix(line6)
7996: stepName = "profile3.Dimensions.Constraint"
7997: profile3.Dimensions.Constraint = False
7998: stepName = "profile3.Dimensions.AddLength"
7999: dimension8 = profile3.Dimensions.AddLength(line4)
8000: stepName = "profile3.Dimensions.AddLength"
8001: dimension9 = profile3.Dimensions.AddLength(line5)
8002: stepName = "profile3.End"
8003: validation10 = profile3.[End](12)
8004: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
8005: stepName = "profile3.Visible"
8006: profile3.Visible = False
8007: stepName = "doc.SetGlobalParameter"
8008: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
8009: stepName = "doc.SetGlobalParameter"
8010: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
8011: stepName = "doc.SetGlobalParameter"
8012: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
8013: stepName = "helpers.BodyVolume"
8014: volume11 = BodyVolume(doc)
8015: stepName = "doc.Models.AddBaseTab"
8016: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
8017: stepName = "helpers.CheckFeature"
8018: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
8019: stepName = "helpers.EdgeAt"
8020: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
8021: stepName = "helpers.EdgeAt"
8022: edge13 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
8023: stepName = "helpers.BodyVolume"
8024: volume15 = BodyVolume(doc)
8025: stepName = "model.Rounds.Add"
8026: array136 = TypedArray("Edge", New Object() {edge12, edge13})
8027: array137 = TypedArray("Double", New Object() {0.003, 0.003})
8028: round14 = model.Rounds.Add(2, array136, array137)
8029: stepName = "helpers.CheckFeature"
8030: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "S15b"
8032: stepName = "helpers.BasePlane"
8033: plane1 = BasePlane(doc, "XY")
8034: stepName = "doc.ProfileSets.Add"
8035: ps2 = doc.ProfileSets.Add()
8036: stepName = "ps2.Profiles.Add"
8037: profile3 = ps2.Profiles.Add(plane1)
8038: stepName = "profile3.Lines2d.AddBy2Points"
8039: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
8040: stepName = "profile3.Lines2d.AddBy2Points"
8041: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
8042: stepName = "profile3.Lines2d.AddBy2Points"
8043: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
8044: stepName = "profile3.Lines2d.AddBy2Points"
8045: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
8046: stepName = "profile3.Relations2d.AddKeypoint"
8047: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8048: stepName = "profile3.Relations2d.AddKeypoint"
8049: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8050: stepName = "profile3.Relations2d.AddKeypoint"
8051: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8052: stepName = "profile3.Relations2d.AddKeypoint"
8053: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8054: stepName = "profile3.Relations2d.AddFix"
8055: profile3.Relations2d.AddFix(line4)
8056: stepName = "profile3.Relations2d.AddFix"
8057: profile3.Relations2d.AddFix(line6)
8058: stepName = "profile3.Dimensions.Constraint"
8059: profile3.Dimensions.Constraint = False
8060: stepName = "profile3.Dimensions.AddLength"
8061: dimension8 = profile3.Dimensions.AddLength(line4)
8062: stepName = "profile3.Dimensions.AddLength"
8063: dimension9 = profile3.Dimensions.AddLength(line5)
8064: stepName = "profile3.End"
8065: validation10 = profile3.[End](12)
8066: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
8067: stepName = "profile3.Visible"
8068: profile3.Visible = False
8069: stepName = "doc.SetGlobalParameter"
8070: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
8071: stepName = "doc.SetGlobalParameter"
8072: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
8073: stepName = "doc.SetGlobalParameter"
8074: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
8075: stepName = "helpers.BodyVolume"
8076: volume11 = BodyVolume(doc)
8077: stepName = "doc.Models.AddBaseTab"
8078: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
8079: stepName = "helpers.CheckFeature"
8080: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
8081: stepName = "helpers.EdgeAt"
8082: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
8083: stepName = "helpers.EdgeAt"
8084: edge13 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
8085: stepName = "helpers.BodyVolume"
8086: volume15 = BodyVolume(doc)
8087: stepName = "model.Rounds.Add"
8088: array138 = TypedArray("Edge", New Object() {edge12, edge13})
8089: array139 = TypedArray("Double", New Object() {0.003, 0.003})
8090: round14 = model.Rounds.Add(2, array138, array139)
8091: stepName = "helpers.CheckFeature"
8092: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
8093: stepName = "helpers.FaceAt"
8094: face16 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
8095: stepName = "doc.RefPlanes.AddParallelByDistance"
8096: plane17 = doc.RefPlanes.AddParallelByDistance(face16, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
8097: stepName = "doc.ProfileSets.Add"
8098: ps18 = doc.ProfileSets.Add()
8099: stepName = "ps18.Profiles.Add"
8100: profile19 = ps18.Profiles.Add(plane17)
8101: stepName = "profile19.Lines2d.AddBy2Points"
8102: line20 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, -0.005, 0.05, 0.002, 0), Coordinate(profile19, -0.005, 0.05, 0.002, 1), Coordinate(profile19, 0.01, 0.05, 0.002, 0), Coordinate(profile19, 0.01, 0.05, 0.002, 1))
8103: stepName = "profile19.Lines2d.AddBy2Points"
8104: line21 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, 0.01, 0.05, 0.002, 0), Coordinate(profile19, 0.01, 0.05, 0.002, 1), Coordinate(profile19, 0.01, 0.065, 0.002, 0), Coordinate(profile19, 0.01, 0.065, 0.002, 1))
8105: stepName = "profile19.Lines2d.AddBy2Points"
8106: line22 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, 0.01, 0.065, 0.002, 0), Coordinate(profile19, 0.01, 0.065, 0.002, 1), Coordinate(profile19, -0.005, 0.065, 0.002, 0), Coordinate(profile19, -0.005, 0.065, 0.002, 1))
8107: stepName = "profile19.Lines2d.AddBy2Points"
8108: line23 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, -0.005, 0.065, 0.002, 0), Coordinate(profile19, -0.005, 0.065, 0.002, 1), Coordinate(profile19, -0.005, 0.05, 0.002, 0), Coordinate(profile19, -0.005, 0.05, 0.002, 1))
8109: stepName = "profile19.Relations2d.AddKeypoint"
8110: profile19.Relations2d.AddKeypoint(line20, 1, line21, 0)
8111: stepName = "profile19.Relations2d.AddKeypoint"
8112: profile19.Relations2d.AddKeypoint(line21, 1, line22, 0)
8113: stepName = "profile19.Relations2d.AddKeypoint"
8114: profile19.Relations2d.AddKeypoint(line22, 1, line23, 0)
8115: stepName = "profile19.Relations2d.AddKeypoint"
8116: profile19.Relations2d.AddKeypoint(line23, 1, line20, 0)
8117: stepName = "profile19.Relations2d.AddFix"
8118: profile19.Relations2d.AddFix(line20)
8119: stepName = "profile19.Relations2d.AddFix"
8120: profile19.Relations2d.AddFix(line22)
8121: stepName = "profile19.Dimensions.Constraint"
8122: profile19.Dimensions.Constraint = False
8123: stepName = "profile19.Dimensions.AddLength"
8124: dimension24 = profile19.Dimensions.AddLength(line20)
8125: stepName = "profile19.Dimensions.AddLength"
8126: dimension25 = profile19.Dimensions.AddLength(line21)
8127: stepName = "profile19.End"
8128: validation26 = profile19.[End](12)
8129: If CInt(validation26) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation26))
8130: stepName = "profile19.Visible"
8131: profile19.Visible = False
8132: stepName = "helpers.BodyVolume"
8133: volume28 = BodyVolume(doc)
8134: stepName = "model.ExtrudedCutouts.AddThroughAll"
8135: feature27 = model.ExtrudedCutouts.AddThroughAll(profile19, 1, PlaneSide(plane17, 2, 1))
8136: stepName = "helpers.CheckFeature"
8137: CheckFeature(doc, feature27, volume28, "change", "model.ExtrudedCutouts.AddThroughAll", False)
            Case "X01a"
8139: stepName = "helpers.BasePlane"
8140: plane1 = BasePlane(doc, "XY")
8141: stepName = "doc.ProfileSets.Add"
8142: ps2 = doc.ProfileSets.Add()
8143: stepName = "ps2.Profiles.Add"
8144: profile3 = ps2.Profiles.Add(plane1)
8145: stepName = "profile3.Lines2d.AddBy2Points"
8146: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
8147: stepName = "profile3.Lines2d.AddBy2Points"
8148: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
8149: stepName = "profile3.Lines2d.AddBy2Points"
8150: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1))
8151: stepName = "profile3.Lines2d.AddBy2Points"
8152: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
8153: stepName = "profile3.Relations2d.AddKeypoint"
8154: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8155: stepName = "profile3.Relations2d.AddKeypoint"
8156: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8157: stepName = "profile3.Relations2d.AddKeypoint"
8158: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8159: stepName = "profile3.Relations2d.AddKeypoint"
8160: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8161: stepName = "profile3.Relations2d.AddFix"
8162: profile3.Relations2d.AddFix(line4)
8163: stepName = "profile3.Relations2d.AddFix"
8164: profile3.Relations2d.AddFix(line6)
8165: stepName = "profile3.Dimensions.Constraint"
8166: profile3.Dimensions.Constraint = False
8167: stepName = "profile3.Dimensions.AddLength"
8168: dimension8 = profile3.Dimensions.AddLength(line4)
8169: stepName = "profile3.Dimensions.AddLength"
8170: dimension9 = profile3.Dimensions.AddLength(line5)
8171: stepName = "profile3.Lines2d.AddBy2Points"
8172: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
8173: stepName = "profile3.Lines2d.AddBy2Points"
8174: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
8175: stepName = "profile3.Lines2d.AddBy2Points"
8176: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
8177: stepName = "profile3.Lines2d.AddBy2Points"
8178: line13 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
8179: stepName = "profile3.Relations2d.AddKeypoint"
8180: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
8181: stepName = "profile3.Relations2d.AddKeypoint"
8182: profile3.Relations2d.AddKeypoint(line11, 1, line12, 0)
8183: stepName = "profile3.Relations2d.AddKeypoint"
8184: profile3.Relations2d.AddKeypoint(line12, 1, line13, 0)
8185: stepName = "profile3.Relations2d.AddKeypoint"
8186: profile3.Relations2d.AddKeypoint(line13, 1, line10, 0)
8187: stepName = "profile3.Relations2d.AddFix"
8188: profile3.Relations2d.AddFix(line10)
8189: stepName = "profile3.Relations2d.AddFix"
8190: profile3.Relations2d.AddFix(line12)
8191: stepName = "profile3.Dimensions.Constraint"
8192: profile3.Dimensions.Constraint = False
8193: stepName = "profile3.Dimensions.AddLength"
8194: dimension14 = profile3.Dimensions.AddLength(line10)
8195: stepName = "profile3.Dimensions.AddLength"
8196: dimension15 = profile3.Dimensions.AddLength(line11)
8197: stepName = "profile3.End"
8198: validation16 = profile3.[End](1)
8199: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
8200: stepName = "profile3.Visible"
8201: profile3.Visible = False
8202: stepName = "helpers.BodyVolume"
8203: volume17 = BodyVolume(doc)
8204: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8205: array140 = TypedArray("Profile", New Object() {profile3})
8206: model = doc.Models.AddFiniteExtrudedProtrusion(1, array140, PlaneSide(plane1, 2, 2), 0.005)
8207: stepName = "helpers.CheckFeature"
8208: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8209: stepName = "model.ExtrudedProtrusions.Item"
8210: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "X01b"
8212: stepName = "helpers.BasePlane"
8213: plane1 = BasePlane(doc, "XY")
8214: stepName = "doc.ProfileSets.Add"
8215: ps2 = doc.ProfileSets.Add()
8216: stepName = "ps2.Profiles.Add"
8217: profile3 = ps2.Profiles.Add(plane1)
8218: stepName = "profile3.Lines2d.AddBy2Points"
8219: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
8220: stepName = "profile3.Lines2d.AddBy2Points"
8221: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
8222: stepName = "profile3.Lines2d.AddBy2Points"
8223: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1))
8224: stepName = "profile3.Lines2d.AddBy2Points"
8225: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
8226: stepName = "profile3.Relations2d.AddKeypoint"
8227: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8228: stepName = "profile3.Relations2d.AddKeypoint"
8229: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8230: stepName = "profile3.Relations2d.AddKeypoint"
8231: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8232: stepName = "profile3.Relations2d.AddKeypoint"
8233: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8234: stepName = "profile3.Relations2d.AddFix"
8235: profile3.Relations2d.AddFix(line4)
8236: stepName = "profile3.Relations2d.AddFix"
8237: profile3.Relations2d.AddFix(line6)
8238: stepName = "profile3.Dimensions.Constraint"
8239: profile3.Dimensions.Constraint = False
8240: stepName = "profile3.Dimensions.AddLength"
8241: dimension8 = profile3.Dimensions.AddLength(line4)
8242: stepName = "profile3.Dimensions.AddLength"
8243: dimension9 = profile3.Dimensions.AddLength(line5)
8244: stepName = "profile3.Lines2d.AddBy2Points"
8245: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
8246: stepName = "profile3.Lines2d.AddBy2Points"
8247: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
8248: stepName = "profile3.Lines2d.AddBy2Points"
8249: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
8250: stepName = "profile3.Lines2d.AddBy2Points"
8251: line13 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
8252: stepName = "profile3.Relations2d.AddKeypoint"
8253: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
8254: stepName = "profile3.Relations2d.AddKeypoint"
8255: profile3.Relations2d.AddKeypoint(line11, 1, line12, 0)
8256: stepName = "profile3.Relations2d.AddKeypoint"
8257: profile3.Relations2d.AddKeypoint(line12, 1, line13, 0)
8258: stepName = "profile3.Relations2d.AddKeypoint"
8259: profile3.Relations2d.AddKeypoint(line13, 1, line10, 0)
8260: stepName = "profile3.Relations2d.AddFix"
8261: profile3.Relations2d.AddFix(line10)
8262: stepName = "profile3.Relations2d.AddFix"
8263: profile3.Relations2d.AddFix(line12)
8264: stepName = "profile3.Dimensions.Constraint"
8265: profile3.Dimensions.Constraint = False
8266: stepName = "profile3.Dimensions.AddLength"
8267: dimension14 = profile3.Dimensions.AddLength(line10)
8268: stepName = "profile3.Dimensions.AddLength"
8269: dimension15 = profile3.Dimensions.AddLength(line11)
8270: stepName = "profile3.End"
8271: validation16 = profile3.[End](1)
8272: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
8273: stepName = "profile3.Visible"
8274: profile3.Visible = False
8275: stepName = "helpers.BodyVolume"
8276: volume17 = BodyVolume(doc)
8277: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8278: array141 = TypedArray("Profile", New Object() {profile3})
8279: model = doc.Models.AddFiniteExtrudedProtrusion(1, array141, PlaneSide(plane1, 2, 2), 0.005)
8280: stepName = "helpers.CheckFeature"
8281: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8282: stepName = "model.ExtrudedProtrusions.Item"
8283: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "X01c"
8285: stepName = "helpers.BasePlane"
8286: plane1 = BasePlane(doc, "XY")
8287: stepName = "doc.ProfileSets.Add"
8288: ps2 = doc.ProfileSets.Add()
8289: stepName = "ps2.Profiles.Add"
8290: profile3 = ps2.Profiles.Add(plane1)
8291: stepName = "profile3.Lines2d.AddBy2Points"
8292: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
8293: stepName = "profile3.Lines2d.AddBy2Points"
8294: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
8295: stepName = "profile3.Lines2d.AddBy2Points"
8296: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
8297: stepName = "profile3.Lines2d.AddBy2Points"
8298: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
8299: stepName = "profile3.Relations2d.AddKeypoint"
8300: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8301: stepName = "profile3.Relations2d.AddKeypoint"
8302: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8303: stepName = "profile3.Relations2d.AddKeypoint"
8304: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8305: stepName = "profile3.Relations2d.AddKeypoint"
8306: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8307: stepName = "profile3.Relations2d.AddFix"
8308: profile3.Relations2d.AddFix(line4)
8309: stepName = "profile3.Relations2d.AddFix"
8310: profile3.Relations2d.AddFix(line6)
8311: stepName = "profile3.End"
8312: validation8 = profile3.[End](1)
8313: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
8314: stepName = "profile3.Visible"
8315: profile3.Visible = False
8316: stepName = "helpers.BodyVolume"
8317: volume9 = BodyVolume(doc)
8318: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8319: array142 = TypedArray("Profile", New Object() {profile3})
8320: model = doc.Models.AddFiniteExtrudedProtrusion(1, array142, PlaneSide(plane1, 2, 2), 0.005)
8321: stepName = "helpers.CheckFeature"
8322: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8323: stepName = "model.ExtrudedProtrusions.Item"
8324: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X02a"
8326: stepName = "helpers.BasePlane"
8327: plane1 = BasePlane(doc, "XY")
8328: stepName = "doc.ProfileSets.Add"
8329: ps2 = doc.ProfileSets.Add()
8330: stepName = "ps2.Profiles.Add"
8331: profile3 = ps2.Profiles.Add(plane1)
8332: stepName = "profile3.Lines2d.AddBy2Points"
8333: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1))
8334: stepName = "profile3.Lines2d.AddBy2Points"
8335: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1))
8336: stepName = "profile3.Lines2d.AddBy2Points"
8337: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1))
8338: stepName = "profile3.Lines2d.AddBy2Points"
8339: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1))
8340: stepName = "profile3.Relations2d.AddKeypoint"
8341: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8342: stepName = "profile3.Relations2d.AddKeypoint"
8343: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8344: stepName = "profile3.Relations2d.AddKeypoint"
8345: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8346: stepName = "profile3.Relations2d.AddKeypoint"
8347: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8348: stepName = "profile3.Relations2d.AddFix"
8349: profile3.Relations2d.AddFix(line4)
8350: stepName = "profile3.Relations2d.AddFix"
8351: profile3.Relations2d.AddFix(line6)
8352: stepName = "profile3.Dimensions.Constraint"
8353: profile3.Dimensions.Constraint = False
8354: stepName = "profile3.Dimensions.AddLength"
8355: dimension8 = profile3.Dimensions.AddLength(line4)
8356: stepName = "profile3.Dimensions.AddLength"
8357: dimension9 = profile3.Dimensions.AddLength(line5)
8358: stepName = "profile3.Circles2d.AddByCenterRadius"
8359: circle10 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.005)
8360: stepName = "profile3.Relations2d.AddFix"
8361: profile3.Relations2d.AddFix(circle10)
8362: stepName = "profile3.Dimensions.Constraint"
8363: profile3.Dimensions.Constraint = False
8364: stepName = "profile3.Dimensions.AddCircularDiameter"
8365: dimension11 = profile3.Dimensions.AddCircularDiameter(circle10)
8366: stepName = "profile3.End"
8367: validation12 = profile3.[End](8193)
8368: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
8369: stepName = "profile3.Visible"
8370: profile3.Visible = False
8371: stepName = "helpers.BodyVolume"
8372: volume13 = BodyVolume(doc)
8373: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8374: array143 = TypedArray("Profile", New Object() {profile3})
8375: model = doc.Models.AddFiniteExtrudedProtrusion(1, array143, PlaneSide(plane1, 2, 2), 0.005)
8376: stepName = "helpers.CheckFeature"
8377: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8378: stepName = "model.ExtrudedProtrusions.Item"
8379: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X02b"
8381: stepName = "helpers.BasePlane"
8382: plane1 = BasePlane(doc, "XY")
8383: stepName = "doc.ProfileSets.Add"
8384: ps2 = doc.ProfileSets.Add()
8385: stepName = "ps2.Profiles.Add"
8386: profile3 = ps2.Profiles.Add(plane1)
8387: stepName = "profile3.Circles2d.AddByCenterRadius"
8388: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.005)
8389: stepName = "profile3.Relations2d.AddFix"
8390: profile3.Relations2d.AddFix(circle4)
8391: stepName = "profile3.End"
8392: validation5 = profile3.[End](1)
8393: If CInt(validation5) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation5))
8394: stepName = "profile3.Visible"
8395: profile3.Visible = False
8396: stepName = "helpers.BodyVolume"
8397: volume6 = BodyVolume(doc)
8398: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8399: array144 = TypedArray("Profile", New Object() {profile3})
8400: model = doc.Models.AddFiniteExtrudedProtrusion(1, array144, PlaneSide(plane1, 2, 2), 0.005)
8401: stepName = "helpers.CheckFeature"
8402: CheckFeature(doc, model, volume6, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8403: stepName = "model.ExtrudedProtrusions.Item"
8404: feature7 = model.ExtrudedProtrusions.Item(1)
            Case "X02c"
8406: stepName = "helpers.BasePlane"
8407: plane1 = BasePlane(doc, "XY")
8408: stepName = "doc.ProfileSets.Add"
8409: ps2 = doc.ProfileSets.Add()
8410: stepName = "ps2.Profiles.Add"
8411: profile3 = ps2.Profiles.Add(plane1)
8412: stepName = "profile3.Lines2d.AddBy2Points"
8413: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1))
8414: stepName = "profile3.Lines2d.AddBy2Points"
8415: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1))
8416: stepName = "profile3.Lines2d.AddBy2Points"
8417: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1))
8418: stepName = "profile3.Lines2d.AddBy2Points"
8419: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1))
8420: stepName = "profile3.Relations2d.AddKeypoint"
8421: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8422: stepName = "profile3.Relations2d.AddKeypoint"
8423: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8424: stepName = "profile3.Relations2d.AddKeypoint"
8425: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8426: stepName = "profile3.Relations2d.AddKeypoint"
8427: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8428: stepName = "profile3.Relations2d.AddFix"
8429: profile3.Relations2d.AddFix(line4)
8430: stepName = "profile3.Relations2d.AddFix"
8431: profile3.Relations2d.AddFix(line6)
8432: stepName = "profile3.End"
8433: validation8 = profile3.[End](1)
8434: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
8435: stepName = "profile3.Visible"
8436: profile3.Visible = False
8437: stepName = "helpers.BodyVolume"
8438: volume9 = BodyVolume(doc)
8439: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8440: array145 = TypedArray("Profile", New Object() {profile3})
8441: model = doc.Models.AddFiniteExtrudedProtrusion(1, array145, PlaneSide(plane1, 2, 2), 0.005)
8442: stepName = "helpers.CheckFeature"
8443: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8444: stepName = "model.ExtrudedProtrusions.Item"
8445: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X03a"
8447: stepName = "helpers.BasePlane"
8448: plane1 = BasePlane(doc, "XY")
8449: stepName = "doc.ProfileSets.Add"
8450: ps2 = doc.ProfileSets.Add()
8451: stepName = "ps2.Profiles.Add"
8452: profile3 = ps2.Profiles.Add(plane1)
8453: stepName = "profile3.Lines2d.AddBy2Points"
8454: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
8455: stepName = "profile3.Lines2d.AddBy2Points"
8456: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
8457: stepName = "profile3.Lines2d.AddBy2Points"
8458: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
8459: stepName = "profile3.Lines2d.AddBy2Points"
8460: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
8461: stepName = "profile3.Relations2d.AddKeypoint"
8462: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8463: stepName = "profile3.Relations2d.AddKeypoint"
8464: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8465: stepName = "profile3.Relations2d.AddKeypoint"
8466: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8467: stepName = "profile3.Relations2d.AddKeypoint"
8468: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8469: stepName = "profile3.Relations2d.AddFix"
8470: profile3.Relations2d.AddFix(line4)
8471: stepName = "profile3.Relations2d.AddFix"
8472: profile3.Relations2d.AddFix(line6)
8473: stepName = "profile3.End"
8474: validation8 = profile3.[End](1)
8475: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
8476: stepName = "profile3.Visible"
8477: profile3.Visible = False
8478: stepName = "helpers.BodyVolume"
8479: volume9 = BodyVolume(doc)
8480: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8481: array146 = TypedArray("Profile", New Object() {profile3})
8482: model = doc.Models.AddFiniteExtrudedProtrusion(1, array146, PlaneSide(plane1, 2, 2), 0.005)
8483: stepName = "helpers.CheckFeature"
8484: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8485: stepName = "model.ExtrudedProtrusions.Item"
8486: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X03b"
8488: stepName = "helpers.BasePlane"
8489: plane1 = BasePlane(doc, "XY")
8490: stepName = "doc.ProfileSets.Add"
8491: ps2 = doc.ProfileSets.Add()
8492: stepName = "ps2.Profiles.Add"
8493: profile3 = ps2.Profiles.Add(plane1)
8494: stepName = "profile3.Lines2d.AddBy2Points"
8495: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
8496: stepName = "profile3.Lines2d.AddBy2Points"
8497: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
8498: stepName = "profile3.Lines2d.AddBy2Points"
8499: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
8500: stepName = "profile3.Lines2d.AddBy2Points"
8501: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
8502: stepName = "profile3.Relations2d.AddKeypoint"
8503: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8504: stepName = "profile3.Relations2d.AddKeypoint"
8505: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8506: stepName = "profile3.Relations2d.AddKeypoint"
8507: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8508: stepName = "profile3.Relations2d.AddKeypoint"
8509: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8510: stepName = "profile3.Relations2d.AddFix"
8511: profile3.Relations2d.AddFix(line4)
8512: stepName = "profile3.Relations2d.AddFix"
8513: profile3.Relations2d.AddFix(line6)
8514: stepName = "profile3.End"
8515: validation8 = profile3.[End](1)
8516: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
8517: stepName = "profile3.Visible"
8518: profile3.Visible = False
8519: stepName = "helpers.BodyVolume"
8520: volume9 = BodyVolume(doc)
8521: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8522: array147 = TypedArray("Profile", New Object() {profile3})
8523: model = doc.Models.AddFiniteExtrudedProtrusion(1, array147, PlaneSide(plane1, 2, 2), 0.005)
8524: stepName = "helpers.CheckFeature"
8525: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8526: stepName = "model.ExtrudedProtrusions.Item"
8527: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X03c"
8529: stepName = "helpers.BasePlane"
8530: plane1 = BasePlane(doc, "XY")
8531: stepName = "doc.ProfileSets.Add"
8532: ps2 = doc.ProfileSets.Add()
8533: stepName = "ps2.Profiles.Add"
8534: profile3 = ps2.Profiles.Add(plane1)
8535: stepName = "profile3.Lines2d.AddBy2Points"
8536: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
8537: stepName = "profile3.Lines2d.AddBy2Points"
8538: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
8539: stepName = "profile3.Lines2d.AddBy2Points"
8540: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
8541: stepName = "profile3.Lines2d.AddBy2Points"
8542: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
8543: stepName = "profile3.Lines2d.AddBy2Points"
8544: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
8545: stepName = "profile3.Lines2d.AddBy2Points"
8546: line9 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.05, 0.03, 0.0, 0), Coordinate(profile3, 0.05, 0.03, 0.0, 1))
8547: stepName = "profile3.Lines2d.AddBy2Points"
8548: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.03, 0.0, 0), Coordinate(profile3, 0.05, 0.03, 0.0, 1), Coordinate(profile3, 0.02, 0.03, 0.0, 0), Coordinate(profile3, 0.02, 0.03, 0.0, 1))
8549: stepName = "profile3.Lines2d.AddBy2Points"
8550: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.03, 0.0, 0), Coordinate(profile3, 0.02, 0.03, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
8551: stepName = "profile3.Relations2d.AddKeypoint"
8552: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8553: stepName = "profile3.Relations2d.AddKeypoint"
8554: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8555: stepName = "profile3.Relations2d.AddKeypoint"
8556: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8557: stepName = "profile3.Relations2d.AddKeypoint"
8558: profile3.Relations2d.AddKeypoint(line7, 1, line8, 0)
8559: stepName = "profile3.Relations2d.AddKeypoint"
8560: profile3.Relations2d.AddKeypoint(line8, 1, line9, 0)
8561: stepName = "profile3.Relations2d.AddKeypoint"
8562: profile3.Relations2d.AddKeypoint(line9, 1, line10, 0)
8563: stepName = "profile3.Relations2d.AddKeypoint"
8564: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
8565: stepName = "profile3.Relations2d.AddKeypoint"
8566: profile3.Relations2d.AddKeypoint(line11, 1, line4, 0)
8567: stepName = "profile3.Relations2d.AddFix"
8568: profile3.Relations2d.AddFix(line4)
8569: stepName = "profile3.Relations2d.AddFix"
8570: profile3.Relations2d.AddFix(line6)
8571: stepName = "profile3.Relations2d.AddFix"
8572: profile3.Relations2d.AddFix(line8)
8573: stepName = "profile3.Relations2d.AddFix"
8574: profile3.Relations2d.AddFix(line10)
8575: stepName = "profile3.End"
8576: validation12 = profile3.[End](1)
8577: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
8578: stepName = "profile3.Visible"
8579: profile3.Visible = False
8580: stepName = "helpers.BodyVolume"
8581: volume13 = BodyVolume(doc)
8582: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8583: array148 = TypedArray("Profile", New Object() {profile3})
8584: model = doc.Models.AddFiniteExtrudedProtrusion(1, array148, PlaneSide(plane1, 2, 2), 0.005)
8585: stepName = "helpers.CheckFeature"
8586: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8587: stepName = "model.ExtrudedProtrusions.Item"
8588: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X04a"
8590: stepName = "helpers.BasePlane"
8591: plane1 = BasePlane(doc, "XY")
8592: stepName = "doc.ProfileSets.Add"
8593: ps2 = doc.ProfileSets.Add()
8594: stepName = "ps2.Profiles.Add"
8595: profile3 = ps2.Profiles.Add(plane1)
8596: stepName = "profile3.Lines2d.AddBy2Points"
8597: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
8598: stepName = "profile3.Lines2d.AddBy2Points"
8599: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
8600: stepName = "profile3.Lines2d.AddBy2Points"
8601: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
8602: stepName = "profile3.Lines2d.AddBy2Points"
8603: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
8604: stepName = "profile3.Relations2d.AddKeypoint"
8605: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8606: stepName = "profile3.Relations2d.AddKeypoint"
8607: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8608: stepName = "profile3.Relations2d.AddKeypoint"
8609: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8610: stepName = "profile3.Relations2d.AddKeypoint"
8611: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8612: stepName = "profile3.Relations2d.AddFix"
8613: profile3.Relations2d.AddFix(line4)
8614: stepName = "profile3.Relations2d.AddFix"
8615: profile3.Relations2d.AddFix(line6)
8616: stepName = "profile3.Dimensions.Constraint"
8617: profile3.Dimensions.Constraint = False
8618: stepName = "profile3.Dimensions.AddLength"
8619: dimension8 = profile3.Dimensions.AddLength(line4)
8620: stepName = "profile3.Dimensions.AddLength"
8621: dimension9 = profile3.Dimensions.AddLength(line5)
8622: stepName = "profile3.End"
8623: validation10 = profile3.[End](12)
8624: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
8625: stepName = "profile3.Visible"
8626: profile3.Visible = False
8627: stepName = "helpers.BodyVolume"
8628: volume11 = BodyVolume(doc)
8629: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8630: array149 = TypedArray("Profile", New Object() {profile3})
8631: model = doc.Models.AddFiniteExtrudedProtrusion(1, array149, PlaneSide(plane1, 2, 2), 0.01)
8632: stepName = "helpers.CheckFeature"
8633: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8634: stepName = "model.ExtrudedProtrusions.Item"
8635: feature12 = model.ExtrudedProtrusions.Item(1)
8636: stepName = "helpers.FaceAt"
8637: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
8638: stepName = "doc.RefPlanes.AddParallelByDistance"
8639: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
8640: stepName = "doc.ProfileSets.Add"
8641: ps15 = doc.ProfileSets.Add()
8642: stepName = "ps15.Profiles.Add"
8643: profile16 = ps15.Profiles.Add(plane14)
8644: stepName = "profile16.Lines2d.AddBy2Points"
8645: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.015, 0.01, 0), Coordinate(profile16, -0.005, 0.015, 0.01, 1), Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1))
8646: stepName = "profile16.Dimensions.Constraint"
8647: profile16.Dimensions.Constraint = False
8648: stepName = "profile16.Dimensions.AddLength"
8649: dimension18 = profile16.Dimensions.AddLength(line17)
8650: stepName = "profile16.Lines2d.AddBy2Points"
8651: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1))
8652: stepName = "profile16.Dimensions.Constraint"
8653: profile16.Dimensions.Constraint = False
8654: stepName = "profile16.Dimensions.AddLength"
8655: dimension20 = profile16.Dimensions.AddLength(line19)
8656: stepName = "profile16.Lines2d.AddBy2Points"
8657: line21 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.015, 0.01, 0), Coordinate(profile16, 0.005, 0.015, 0.01, 1))
8658: stepName = "profile16.Dimensions.Constraint"
8659: profile16.Dimensions.Constraint = False
8660: stepName = "profile16.Dimensions.AddLength"
8661: dimension22 = profile16.Dimensions.AddLength(line21)
8662: stepName = "profile16.Relations2d.AddKeypoint"
8663: profile16.Relations2d.AddKeypoint(line17, 1, line19, 0)
8664: stepName = "profile16.Relations2d.AddKeypoint"
8665: profile16.Relations2d.AddKeypoint(line19, 1, line21, 0)
8666: stepName = "profile16.Relations2d.AddFix"
8667: profile16.Relations2d.AddFix(line17)
8668: stepName = "helpers.EdgeAt"
8669: edge23 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
8670: stepName = "profile16.ProjectEdge"
8671: profile16.ProjectEdge(edge23)
8672: stepName = "profile16.End"
8673: validation24 = profile16.[End](1)
8674: stepName = "profile16.Visible"
8675: profile16.Visible = False
8676: stepName = "helpers.BodyVolume"
8677: volume26 = BodyVolume(doc)
8678: stepName = "model.ExtrudedProtrusions.AddFinite"
8679: feature25 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 2, 2), 0.005)
8680: stepName = "helpers.CheckFeature"
8681: CheckFeature(doc, feature25, volume26, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "X04b"
8683: stepName = "helpers.BasePlane"
8684: plane1 = BasePlane(doc, "XY")
8685: stepName = "doc.ProfileSets.Add"
8686: ps2 = doc.ProfileSets.Add()
8687: stepName = "ps2.Profiles.Add"
8688: profile3 = ps2.Profiles.Add(plane1)
8689: stepName = "profile3.Lines2d.AddBy2Points"
8690: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
8691: stepName = "profile3.Lines2d.AddBy2Points"
8692: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
8693: stepName = "profile3.Lines2d.AddBy2Points"
8694: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
8695: stepName = "profile3.Lines2d.AddBy2Points"
8696: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
8697: stepName = "profile3.Relations2d.AddKeypoint"
8698: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8699: stepName = "profile3.Relations2d.AddKeypoint"
8700: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8701: stepName = "profile3.Relations2d.AddKeypoint"
8702: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8703: stepName = "profile3.Relations2d.AddKeypoint"
8704: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8705: stepName = "profile3.Relations2d.AddFix"
8706: profile3.Relations2d.AddFix(line4)
8707: stepName = "profile3.Relations2d.AddFix"
8708: profile3.Relations2d.AddFix(line6)
8709: stepName = "profile3.Dimensions.Constraint"
8710: profile3.Dimensions.Constraint = False
8711: stepName = "profile3.Dimensions.AddLength"
8712: dimension8 = profile3.Dimensions.AddLength(line4)
8713: stepName = "profile3.Dimensions.AddLength"
8714: dimension9 = profile3.Dimensions.AddLength(line5)
8715: stepName = "profile3.End"
8716: validation10 = profile3.[End](12)
8717: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
8718: stepName = "profile3.Visible"
8719: profile3.Visible = False
8720: stepName = "helpers.BodyVolume"
8721: volume11 = BodyVolume(doc)
8722: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8723: array150 = TypedArray("Profile", New Object() {profile3})
8724: model = doc.Models.AddFiniteExtrudedProtrusion(1, array150, PlaneSide(plane1, 2, 2), 0.01)
8725: stepName = "helpers.CheckFeature"
8726: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8727: stepName = "model.ExtrudedProtrusions.Item"
8728: feature12 = model.ExtrudedProtrusions.Item(1)
8729: stepName = "helpers.FaceAt"
8730: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
8731: stepName = "doc.RefPlanes.AddParallelByDistance"
8732: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
8733: stepName = "doc.ProfileSets.Add"
8734: ps15 = doc.ProfileSets.Add()
8735: stepName = "ps15.Profiles.Add"
8736: profile16 = ps15.Profiles.Add(plane14)
8737: stepName = "profile16.Lines2d.AddBy2Points"
8738: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.015, 0.01, 0), Coordinate(profile16, -0.005, 0.015, 0.01, 1), Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1))
8739: stepName = "profile16.Dimensions.Constraint"
8740: profile16.Dimensions.Constraint = False
8741: stepName = "profile16.Dimensions.AddLength"
8742: dimension18 = profile16.Dimensions.AddLength(line17)
8743: stepName = "profile16.Lines2d.AddBy2Points"
8744: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1))
8745: stepName = "profile16.Dimensions.Constraint"
8746: profile16.Dimensions.Constraint = False
8747: stepName = "profile16.Dimensions.AddLength"
8748: dimension20 = profile16.Dimensions.AddLength(line19)
8749: stepName = "profile16.Lines2d.AddBy2Points"
8750: line21 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.015, 0.01, 0), Coordinate(profile16, 0.005, 0.015, 0.01, 1))
8751: stepName = "profile16.Dimensions.Constraint"
8752: profile16.Dimensions.Constraint = False
8753: stepName = "profile16.Dimensions.AddLength"
8754: dimension22 = profile16.Dimensions.AddLength(line21)
8755: stepName = "profile16.Relations2d.AddKeypoint"
8756: profile16.Relations2d.AddKeypoint(line17, 1, line19, 0)
8757: stepName = "profile16.Relations2d.AddKeypoint"
8758: profile16.Relations2d.AddKeypoint(line19, 1, line21, 0)
8759: stepName = "profile16.Relations2d.AddFix"
8760: profile16.Relations2d.AddFix(line17)
8761: stepName = "helpers.EdgeAt"
8762: edge23 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
8763: stepName = "profile16.ProjectEdge"
8764: profile16.ProjectEdge(edge23)
8765: stepName = "profile16.End"
8766: validation24 = profile16.[End](1)
8767: stepName = "profile16.Visible"
8768: profile16.Visible = False
8769: stepName = "helpers.BodyVolume"
8770: volume26 = BodyVolume(doc)
8771: stepName = "model.ExtrudedCutouts.AddFinite"
8772: feature25 = model.ExtrudedCutouts.AddFinite(profile16, 1, PlaneSide(plane14, 2, 1), 0.003)
8773: stepName = "helpers.CheckFeature"
8774: CheckFeature(doc, feature25, volume26, "change", "model.ExtrudedCutouts.AddFinite", False)
            Case "X05a"
8776: stepName = "helpers.BasePlane"
8777: plane1 = BasePlane(doc, "XY")
8778: stepName = "doc.ProfileSets.Add"
8779: ps2 = doc.ProfileSets.Add()
8780: stepName = "ps2.Profiles.Add"
8781: profile3 = ps2.Profiles.Add(plane1)
8782: stepName = "profile3.Lines2d.AddBy2Points"
8783: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
8784: stepName = "profile3.Lines2d.AddBy2Points"
8785: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
8786: stepName = "profile3.Lines2d.AddBy2Points"
8787: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
8788: stepName = "profile3.Lines2d.AddBy2Points"
8789: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
8790: stepName = "profile3.Relations2d.AddKeypoint"
8791: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8792: stepName = "profile3.Relations2d.AddKeypoint"
8793: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8794: stepName = "profile3.Relations2d.AddKeypoint"
8795: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8796: stepName = "profile3.Relations2d.AddKeypoint"
8797: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8798: stepName = "profile3.Relations2d.AddFix"
8799: profile3.Relations2d.AddFix(line4)
8800: stepName = "profile3.Relations2d.AddFix"
8801: profile3.Relations2d.AddFix(line6)
8802: stepName = "profile3.End"
8803: validation8 = profile3.[End](1)
8804: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
8805: stepName = "profile3.Visible"
8806: profile3.Visible = False
8807: stepName = "helpers.BodyVolume"
8808: volume9 = BodyVolume(doc)
8809: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8810: array151 = TypedArray("Profile", New Object() {profile3})
8811: model = doc.Models.AddFiniteExtrudedProtrusion(1, array151, PlaneSide(plane1, 2, 2), 0.005)
8812: stepName = "helpers.CheckFeature"
8813: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8814: stepName = "model.ExtrudedProtrusions.Item"
8815: feature10 = model.ExtrudedProtrusions.Item(1)
8816: stepName = "helpers.BasePlane"
8817: plane11 = BasePlane(doc, "XY")
8818: stepName = "doc.ProfileSets.Add"
8819: ps12 = doc.ProfileSets.Add()
8820: stepName = "ps12.Profiles.Add"
8821: profile13 = ps12.Profiles.Add(plane11)
8822: stepName = "profile13.Lines2d.AddBy2Points"
8823: line14 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1))
8824: stepName = "profile13.Lines2d.AddBy2Points"
8825: line15 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1))
8826: stepName = "profile13.Lines2d.AddBy2Points"
8827: line16 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1))
8828: stepName = "profile13.Lines2d.AddBy2Points"
8829: line17 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1))
8830: stepName = "profile13.Relations2d.AddKeypoint"
8831: profile13.Relations2d.AddKeypoint(line14, 1, line15, 0)
8832: stepName = "profile13.Relations2d.AddKeypoint"
8833: profile13.Relations2d.AddKeypoint(line15, 1, line16, 0)
8834: stepName = "profile13.Relations2d.AddKeypoint"
8835: profile13.Relations2d.AddKeypoint(line16, 1, line17, 0)
8836: stepName = "profile13.Relations2d.AddKeypoint"
8837: profile13.Relations2d.AddKeypoint(line17, 1, line14, 0)
8838: stepName = "profile13.Relations2d.AddFix"
8839: profile13.Relations2d.AddFix(line14)
8840: stepName = "profile13.Relations2d.AddFix"
8841: profile13.Relations2d.AddFix(line16)
8842: stepName = "profile13.End"
8843: validation18 = profile13.[End](1)
8844: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
8845: stepName = "profile13.Visible"
8846: profile13.Visible = False
8847: stepName = "helpers.BodyVolume"
8848: volume20 = BodyVolume(doc)
8849: stepName = "model.ExtrudedProtrusions.AddFinite"
8850: feature19 = model.ExtrudedProtrusions.AddFinite(profile13, 1, PlaneSide(plane11, 2, 2), 0.01)
8851: stepName = "helpers.CheckFeature"
8852: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "X05b"
8854: stepName = "helpers.BasePlane"
8855: plane1 = BasePlane(doc, "XY")
8856: stepName = "doc.ProfileSets.Add"
8857: ps2 = doc.ProfileSets.Add()
8858: stepName = "ps2.Profiles.Add"
8859: profile3 = ps2.Profiles.Add(plane1)
8860: stepName = "profile3.Lines2d.AddBy2Points"
8861: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
8862: stepName = "profile3.Lines2d.AddBy2Points"
8863: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
8864: stepName = "profile3.Lines2d.AddBy2Points"
8865: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
8866: stepName = "profile3.Lines2d.AddBy2Points"
8867: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
8868: stepName = "profile3.Relations2d.AddKeypoint"
8869: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8870: stepName = "profile3.Relations2d.AddKeypoint"
8871: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8872: stepName = "profile3.Relations2d.AddKeypoint"
8873: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8874: stepName = "profile3.Relations2d.AddKeypoint"
8875: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8876: stepName = "profile3.Relations2d.AddFix"
8877: profile3.Relations2d.AddFix(line4)
8878: stepName = "profile3.Relations2d.AddFix"
8879: profile3.Relations2d.AddFix(line6)
8880: stepName = "profile3.End"
8881: validation8 = profile3.[End](1)
8882: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
8883: stepName = "profile3.Visible"
8884: profile3.Visible = False
8885: stepName = "helpers.BodyVolume"
8886: volume9 = BodyVolume(doc)
8887: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8888: array152 = TypedArray("Profile", New Object() {profile3})
8889: model = doc.Models.AddFiniteExtrudedProtrusion(1, array152, PlaneSide(plane1, 2, 2), 0.005)
8890: stepName = "helpers.CheckFeature"
8891: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8892: stepName = "model.ExtrudedProtrusions.Item"
8893: feature10 = model.ExtrudedProtrusions.Item(1)
8894: stepName = "helpers.BasePlane"
8895: plane11 = BasePlane(doc, "XY")
8896: stepName = "doc.ProfileSets.Add"
8897: ps12 = doc.ProfileSets.Add()
8898: stepName = "ps12.Profiles.Add"
8899: profile13 = ps12.Profiles.Add(plane11)
8900: stepName = "profile13.Lines2d.AddBy2Points"
8901: line14 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1))
8902: stepName = "profile13.Lines2d.AddBy2Points"
8903: line15 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1))
8904: stepName = "profile13.Lines2d.AddBy2Points"
8905: line16 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1))
8906: stepName = "profile13.Lines2d.AddBy2Points"
8907: line17 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1))
8908: stepName = "profile13.Relations2d.AddKeypoint"
8909: profile13.Relations2d.AddKeypoint(line14, 1, line15, 0)
8910: stepName = "profile13.Relations2d.AddKeypoint"
8911: profile13.Relations2d.AddKeypoint(line15, 1, line16, 0)
8912: stepName = "profile13.Relations2d.AddKeypoint"
8913: profile13.Relations2d.AddKeypoint(line16, 1, line17, 0)
8914: stepName = "profile13.Relations2d.AddKeypoint"
8915: profile13.Relations2d.AddKeypoint(line17, 1, line14, 0)
8916: stepName = "profile13.Relations2d.AddFix"
8917: profile13.Relations2d.AddFix(line14)
8918: stepName = "profile13.Relations2d.AddFix"
8919: profile13.Relations2d.AddFix(line16)
8920: stepName = "profile13.End"
8921: validation18 = profile13.[End](1)
8922: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
8923: stepName = "profile13.Visible"
8924: profile13.Visible = False
8925: stepName = "helpers.BodyVolume"
8926: volume20 = BodyVolume(doc)
8927: stepName = "model.ExtrudedProtrusions.AddFinite"
8928: feature19 = model.ExtrudedProtrusions.AddFinite(profile13, 1, PlaneSide(plane11, 2, 2), 0.015)
8929: stepName = "helpers.CheckFeature"
8930: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "X06a"
8932: stepName = "helpers.BasePlane"
8933: plane1 = BasePlane(doc, "XY")
8934: stepName = "doc.ProfileSets.Add"
8935: ps2 = doc.ProfileSets.Add()
8936: stepName = "ps2.Profiles.Add"
8937: profile3 = ps2.Profiles.Add(plane1)
8938: stepName = "profile3.Lines2d.AddBy2Points"
8939: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
8940: stepName = "profile3.Dimensions.Constraint"
8941: profile3.Dimensions.Constraint = False
8942: stepName = "profile3.Dimensions.AddLength"
8943: dimension5 = profile3.Dimensions.AddLength(line4)
8944: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
8945: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
8946: stepName = "profile3.Dimensions.Constraint"
8947: profile3.Dimensions.Constraint = False
8948: stepName = "profile3.Dimensions.AddCircularDiameter"
8949: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
8950: stepName = "profile3.Relations2d.AddKeypoint"
8951: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
8952: stepName = "profile3.Relations2d.AddFix"
8953: profile3.Relations2d.AddFix(line4)
8954: stepName = "profile3.End"
8955: validation8 = profile3.[End](12)
8956: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
8957: stepName = "profile3.Visible"
8958: profile3.Visible = False
8959: stepName = "helpers.BodyVolume"
8960: volume9 = BodyVolume(doc)
8961: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8962: array153 = TypedArray("Profile", New Object() {profile3})
8963: model = doc.Models.AddFiniteExtrudedProtrusion(1, array153, PlaneSide(plane1, 2, 2), 0.005)
8964: stepName = "helpers.CheckFeature"
8965: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8966: stepName = "model.ExtrudedProtrusions.Item"
8967: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X06b"
8969: stepName = "helpers.BasePlane"
8970: plane1 = BasePlane(doc, "XY")
8971: stepName = "doc.ProfileSets.Add"
8972: ps2 = doc.ProfileSets.Add()
8973: stepName = "ps2.Profiles.Add"
8974: profile3 = ps2.Profiles.Add(plane1)
8975: stepName = "profile3.Lines2d.AddBy2Points"
8976: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
8977: stepName = "profile3.Dimensions.Constraint"
8978: profile3.Dimensions.Constraint = False
8979: stepName = "profile3.Dimensions.AddLength"
8980: dimension5 = profile3.Dimensions.AddLength(line4)
8981: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
8982: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, -0.0, -0.0, 0.0, 0), Coordinate(profile3, -0.0, -0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
8983: stepName = "profile3.Dimensions.Constraint"
8984: profile3.Dimensions.Constraint = False
8985: stepName = "profile3.Dimensions.AddCircularDiameter"
8986: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
8987: stepName = "profile3.Relations2d.AddKeypoint"
8988: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
8989: stepName = "profile3.Relations2d.AddFix"
8990: profile3.Relations2d.AddFix(line4)
8991: stepName = "profile3.End"
8992: validation8 = profile3.[End](12)
8993: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
8994: stepName = "profile3.Visible"
8995: profile3.Visible = False
8996: stepName = "helpers.BodyVolume"
8997: volume9 = BodyVolume(doc)
8998: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8999: array154 = TypedArray("Profile", New Object() {profile3})
9000: model = doc.Models.AddFiniteExtrudedProtrusion(1, array154, PlaneSide(plane1, 2, 2), 0.005)
9001: stepName = "helpers.CheckFeature"
9002: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9003: stepName = "model.ExtrudedProtrusions.Item"
9004: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X06c"
9006: stepName = "helpers.BasePlane"
9007: plane1 = BasePlane(doc, "XY")
9008: stepName = "doc.ProfileSets.Add"
9009: ps2 = doc.ProfileSets.Add()
9010: stepName = "ps2.Profiles.Add"
9011: profile3 = ps2.Profiles.Add(plane1)
9012: stepName = "profile3.Lines2d.AddBy2Points"
9013: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.005, 0.0, 0), Coordinate(profile3, -0.01, -0.005, 0.0, 1), Coordinate(profile3, 0.01, -0.005, 0.0, 0), Coordinate(profile3, 0.01, -0.005, 0.0, 1))
9014: stepName = "profile3.Dimensions.Constraint"
9015: profile3.Dimensions.Constraint = False
9016: stepName = "profile3.Dimensions.AddLength"
9017: dimension5 = profile3.Dimensions.AddLength(line4)
9018: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
9019: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, -0.005, 0.0, 0), Coordinate(profile3, 0.01, -0.005, 0.0, 1), Coordinate(profile3, 0.01, 0.005, 0.0, 0), Coordinate(profile3, 0.01, 0.005, 0.0, 1))
9020: stepName = "profile3.Dimensions.Constraint"
9021: profile3.Dimensions.Constraint = False
9022: stepName = "profile3.Dimensions.AddCircularDiameter"
9023: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
9024: stepName = "profile3.Lines2d.AddBy2Points"
9025: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.005, 0.0, 0), Coordinate(profile3, 0.01, 0.005, 0.0, 1), Coordinate(profile3, -0.01, 0.005, 0.0, 0), Coordinate(profile3, -0.01, 0.005, 0.0, 1))
9026: stepName = "profile3.Dimensions.Constraint"
9027: profile3.Dimensions.Constraint = False
9028: stepName = "profile3.Dimensions.AddLength"
9029: dimension9 = profile3.Dimensions.AddLength(line8)
9030: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
9031: arc10 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.005, 0.0, 0), Coordinate(profile3, -0.01, 0.005, 0.0, 1), Coordinate(profile3, -0.01, -0.005, 0.0, 0), Coordinate(profile3, -0.01, -0.005, 0.0, 1))
9032: stepName = "profile3.Dimensions.Constraint"
9033: profile3.Dimensions.Constraint = False
9034: stepName = "profile3.Dimensions.AddCircularDiameter"
9035: dimension11 = profile3.Dimensions.AddCircularDiameter(arc10)
9036: stepName = "profile3.Relations2d.AddKeypoint"
9037: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
9038: stepName = "profile3.Relations2d.AddKeypoint"
9039: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
9040: stepName = "profile3.Relations2d.AddKeypoint"
9041: profile3.Relations2d.AddKeypoint(line8, 1, arc10, 1)
9042: stepName = "profile3.Relations2d.AddFix"
9043: profile3.Relations2d.AddFix(line4)
9044: stepName = "profile3.End"
9045: validation12 = profile3.[End](12)
9046: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
9047: stepName = "profile3.Visible"
9048: profile3.Visible = False
9049: stepName = "helpers.BodyVolume"
9050: volume13 = BodyVolume(doc)
9051: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9052: array155 = TypedArray("Profile", New Object() {profile3})
9053: model = doc.Models.AddFiniteExtrudedProtrusion(1, array155, PlaneSide(plane1, 2, 2), 0.005)
9054: stepName = "helpers.CheckFeature"
9055: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9056: stepName = "model.ExtrudedProtrusions.Item"
9057: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X07a"
9059: stepName = "helpers.BasePlane"
9060: plane1 = BasePlane(doc, "XY")
9061: stepName = "doc.ProfileSets.Add"
9062: ps2 = doc.ProfileSets.Add()
9063: stepName = "ps2.Profiles.Add"
9064: profile3 = ps2.Profiles.Add(plane1)
9065: stepName = "profile3.Lines2d.AddBy2Points"
9066: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
9067: stepName = "profile3.Lines2d.AddBy2Points"
9068: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
9069: stepName = "profile3.Lines2d.AddBy2Points"
9070: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
9071: stepName = "profile3.Lines2d.AddBy2Points"
9072: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
9073: stepName = "profile3.Relations2d.AddKeypoint"
9074: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
9075: stepName = "profile3.Relations2d.AddKeypoint"
9076: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
9077: stepName = "profile3.Relations2d.AddKeypoint"
9078: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
9079: stepName = "profile3.Relations2d.AddKeypoint"
9080: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
9081: stepName = "profile3.Relations2d.AddFix"
9082: profile3.Relations2d.AddFix(line4)
9083: stepName = "profile3.Relations2d.AddFix"
9084: profile3.Relations2d.AddFix(line6)
9085: stepName = "profile3.Dimensions.Constraint"
9086: profile3.Dimensions.Constraint = False
9087: stepName = "profile3.Dimensions.AddLength"
9088: dimension8 = profile3.Dimensions.AddLength(line4)
9089: stepName = "profile3.Dimensions.AddLength"
9090: dimension9 = profile3.Dimensions.AddLength(line5)
9091: stepName = "profile3.Lines2d.AddBy2Points"
9092: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
9093: stepName = "profile3.ToggleConstruction"
9094: profile3.ToggleConstruction(line10)
9095: stepName = "profile3.Relations2d.AddFix"
9096: profile3.Relations2d.AddFix(line10)
9097: stepName = "profile3.Lines2d.AddBy2Points"
9098: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
9099: stepName = "profile3.ToggleConstruction"
9100: profile3.ToggleConstruction(line11)
9101: stepName = "profile3.Relations2d.AddFix"
9102: profile3.Relations2d.AddFix(line11)
9103: stepName = "profile3.End"
9104: validation12 = profile3.[End](1)
9105: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
9106: stepName = "profile3.Visible"
9107: profile3.Visible = False
9108: stepName = "helpers.BodyVolume"
9109: volume13 = BodyVolume(doc)
9110: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9111: array156 = TypedArray("Profile", New Object() {profile3})
9112: model = doc.Models.AddFiniteExtrudedProtrusion(1, array156, PlaneSide(plane1, 2, 2), 0.01)
9113: stepName = "helpers.CheckFeature"
9114: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9115: stepName = "model.ExtrudedProtrusions.Item"
9116: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X07b"
9118: stepName = "helpers.BasePlane"
9119: plane1 = BasePlane(doc, "XY")
9120: stepName = "doc.ProfileSets.Add"
9121: ps2 = doc.ProfileSets.Add()
9122: stepName = "ps2.Profiles.Add"
9123: profile3 = ps2.Profiles.Add(plane1)
9124: stepName = "profile3.Lines2d.AddBy2Points"
9125: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
9126: stepName = "profile3.Lines2d.AddBy2Points"
9127: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
9128: stepName = "profile3.Lines2d.AddBy2Points"
9129: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
9130: stepName = "profile3.Lines2d.AddBy2Points"
9131: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
9132: stepName = "profile3.Relations2d.AddKeypoint"
9133: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
9134: stepName = "profile3.Relations2d.AddKeypoint"
9135: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
9136: stepName = "profile3.Relations2d.AddKeypoint"
9137: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
9138: stepName = "profile3.Relations2d.AddKeypoint"
9139: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
9140: stepName = "profile3.Relations2d.AddFix"
9141: profile3.Relations2d.AddFix(line4)
9142: stepName = "profile3.Relations2d.AddFix"
9143: profile3.Relations2d.AddFix(line6)
9144: stepName = "profile3.End"
9145: validation8 = profile3.[End](1)
9146: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9147: stepName = "profile3.Visible"
9148: profile3.Visible = False
9149: stepName = "helpers.BodyVolume"
9150: volume9 = BodyVolume(doc)
9151: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9152: array157 = TypedArray("Profile", New Object() {profile3})
9153: model = doc.Models.AddFiniteExtrudedProtrusion(1, array157, PlaneSide(plane1, 2, 2), 0.01)
9154: stepName = "helpers.CheckFeature"
9155: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9156: stepName = "model.ExtrudedProtrusions.Item"
9157: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X08a"
9159: stepName = "helpers.BasePlane"
9160: plane1 = BasePlane(doc, "XY")
9161: stepName = "doc.ProfileSets.Add"
9162: ps2 = doc.ProfileSets.Add()
9163: stepName = "ps2.Profiles.Add"
9164: profile3 = ps2.Profiles.Add(plane1)
9165: stepName = "profile3.Lines2d.AddBy2Points"
9166: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
9167: stepName = "profile3.Dimensions.Constraint"
9168: profile3.Dimensions.Constraint = False
9169: stepName = "profile3.Dimensions.AddLength"
9170: dimension5 = profile3.Dimensions.AddLength(line4)
9171: stepName = "profile3.Lines2d.AddBy2Points"
9172: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.012, 0.0, 0), Coordinate(profile3, 0.01, 0.012, 0.0, 1))
9173: stepName = "profile3.Dimensions.Constraint"
9174: profile3.Dimensions.Constraint = False
9175: stepName = "profile3.Dimensions.AddLength"
9176: dimension7 = profile3.Dimensions.AddLength(line6)
9177: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
9178: arc8 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.007, 0.012, 0.0, 0), Coordinate(profile3, 0.007, 0.012, 0.0, 1), Coordinate(profile3, 0.01, 0.012, 0.0, 0), Coordinate(profile3, 0.01, 0.012, 0.0, 1), Coordinate(profile3, 0.007, 0.015, 0.0, 0), Coordinate(profile3, 0.007, 0.015, 0.0, 1))
9179: stepName = "profile3.Dimensions.Constraint"
9180: profile3.Dimensions.Constraint = False
9181: stepName = "profile3.Dimensions.AddCircularDiameter"
9182: dimension9 = profile3.Dimensions.AddCircularDiameter(arc8)
9183: stepName = "profile3.Lines2d.AddBy2Points"
9184: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.007, 0.015, 0.0, 0), Coordinate(profile3, 0.007, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
9185: stepName = "profile3.Dimensions.Constraint"
9186: profile3.Dimensions.Constraint = False
9187: stepName = "profile3.Dimensions.AddLength"
9188: dimension11 = profile3.Dimensions.AddLength(line10)
9189: stepName = "profile3.Lines2d.AddBy2Points"
9190: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
9191: stepName = "profile3.Dimensions.Constraint"
9192: profile3.Dimensions.Constraint = False
9193: stepName = "profile3.Dimensions.AddLength"
9194: dimension13 = profile3.Dimensions.AddLength(line12)
9195: stepName = "profile3.Relations2d.AddKeypoint"
9196: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
9197: stepName = "profile3.Relations2d.AddKeypoint"
9198: profile3.Relations2d.AddKeypoint(line6, 1, arc8, 1)
9199: stepName = "profile3.Relations2d.AddKeypoint"
9200: profile3.Relations2d.AddKeypoint(arc8, 2, line10, 0)
9201: stepName = "profile3.Relations2d.AddKeypoint"
9202: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
9203: stepName = "profile3.Relations2d.AddFix"
9204: profile3.Relations2d.AddFix(line4)
9205: stepName = "profile3.End"
9206: validation14 = profile3.[End](12)
9207: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
9208: stepName = "profile3.Visible"
9209: profile3.Visible = False
9210: stepName = "helpers.BodyVolume"
9211: volume15 = BodyVolume(doc)
9212: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9213: array158 = TypedArray("Profile", New Object() {profile3})
9214: model = doc.Models.AddFiniteExtrudedProtrusion(1, array158, PlaneSide(plane1, 2, 2), 0.01)
9215: stepName = "helpers.CheckFeature"
9216: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9217: stepName = "model.ExtrudedProtrusions.Item"
9218: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "X08b"
9220: stepName = "helpers.BasePlane"
9221: plane1 = BasePlane(doc, "XY")
9222: stepName = "doc.ProfileSets.Add"
9223: ps2 = doc.ProfileSets.Add()
9224: stepName = "ps2.Profiles.Add"
9225: profile3 = ps2.Profiles.Add(plane1)
9226: stepName = "profile3.Lines2d.AddBy2Points"
9227: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
9228: stepName = "profile3.Dimensions.Constraint"
9229: profile3.Dimensions.Constraint = False
9230: stepName = "profile3.Dimensions.AddLength"
9231: dimension5 = profile3.Dimensions.AddLength(line4)
9232: stepName = "profile3.Lines2d.AddBy2Points"
9233: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
9234: stepName = "profile3.Dimensions.Constraint"
9235: profile3.Dimensions.Constraint = False
9236: stepName = "profile3.Dimensions.AddLength"
9237: dimension7 = profile3.Dimensions.AddLength(line6)
9238: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
9239: arc8 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.005, 0.01, 0.0, 0), Coordinate(profile3, 0.005, 0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, 0.005, 0.015, 0.0, 0), Coordinate(profile3, 0.005, 0.015, 0.0, 1))
9240: stepName = "profile3.Dimensions.Constraint"
9241: profile3.Dimensions.Constraint = False
9242: stepName = "profile3.Dimensions.AddCircularDiameter"
9243: dimension9 = profile3.Dimensions.AddCircularDiameter(arc8)
9244: stepName = "profile3.Lines2d.AddBy2Points"
9245: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.015, 0.0, 0), Coordinate(profile3, 0.005, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
9246: stepName = "profile3.Dimensions.Constraint"
9247: profile3.Dimensions.Constraint = False
9248: stepName = "profile3.Dimensions.AddLength"
9249: dimension11 = profile3.Dimensions.AddLength(line10)
9250: stepName = "profile3.Lines2d.AddBy2Points"
9251: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
9252: stepName = "profile3.Dimensions.Constraint"
9253: profile3.Dimensions.Constraint = False
9254: stepName = "profile3.Dimensions.AddLength"
9255: dimension13 = profile3.Dimensions.AddLength(line12)
9256: stepName = "profile3.Relations2d.AddKeypoint"
9257: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
9258: stepName = "profile3.Relations2d.AddKeypoint"
9259: profile3.Relations2d.AddKeypoint(line6, 1, arc8, 1)
9260: stepName = "profile3.Relations2d.AddKeypoint"
9261: profile3.Relations2d.AddKeypoint(arc8, 2, line10, 0)
9262: stepName = "profile3.Relations2d.AddKeypoint"
9263: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
9264: stepName = "profile3.Relations2d.AddFix"
9265: profile3.Relations2d.AddFix(line4)
9266: stepName = "profile3.End"
9267: validation14 = profile3.[End](12)
9268: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
9269: stepName = "profile3.Visible"
9270: profile3.Visible = False
9271: stepName = "helpers.BodyVolume"
9272: volume15 = BodyVolume(doc)
9273: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9274: array159 = TypedArray("Profile", New Object() {profile3})
9275: model = doc.Models.AddFiniteExtrudedProtrusion(1, array159, PlaneSide(plane1, 2, 2), 0.01)
9276: stepName = "helpers.CheckFeature"
9277: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9278: stepName = "model.ExtrudedProtrusions.Item"
9279: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "X09a"
9281: stepName = "helpers.BasePlane"
9282: plane1 = BasePlane(doc, "XY")
9283: stepName = "doc.ProfileSets.Add"
9284: ps2 = doc.ProfileSets.Add()
9285: stepName = "ps2.Profiles.Add"
9286: profile3 = ps2.Profiles.Add(plane1)
9287: stepName = "profile3.BSplineCurves2d.AddByPointsWithCloseOption"
9288: array160 = TypedArray("Double", New Object() {Coordinate(profile3, -0.02, 0.0, 0.0, 0), Coordinate(profile3, -0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.0, -0.01, 0.0, 0), Coordinate(profile3, 0.0, -0.01, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1)})
9289: spline4 = profile3.BSplineCurves2d.AddByPointsWithCloseOption(4, 4, array160, True)
9290: stepName = "profile3.End"
9291: validation5 = profile3.[End](12)
9292: If CInt(validation5) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation5))
9293: stepName = "profile3.Visible"
9294: profile3.Visible = False
9295: stepName = "helpers.BodyVolume"
9296: volume6 = BodyVolume(doc)
9297: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9298: array161 = TypedArray("Profile", New Object() {profile3})
9299: model = doc.Models.AddFiniteExtrudedProtrusion(1, array161, PlaneSide(plane1, 2, 2), 0.005)
9300: stepName = "helpers.CheckFeature"
9301: CheckFeature(doc, model, volume6, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9302: stepName = "model.ExtrudedProtrusions.Item"
9303: feature7 = model.ExtrudedProtrusions.Item(1)
            Case "X10a"
9305: stepName = "helpers.BasePlane"
9306: plane1 = BasePlane(doc, "XY")
9307: stepName = "doc.ProfileSets.Add"
9308: ps2 = doc.ProfileSets.Add()
9309: stepName = "ps2.Profiles.Add"
9310: profile3 = ps2.Profiles.Add(plane1)
9311: stepName = "profile3.Circles2d.AddByCenterRadius"
9312: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
9313: stepName = "profile3.Relations2d.AddFix"
9314: profile3.Relations2d.AddFix(circle4)
9315: stepName = "profile3.Dimensions.Constraint"
9316: profile3.Dimensions.Constraint = False
9317: stepName = "profile3.Dimensions.AddCircularDiameter"
9318: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
9319: stepName = "profile3.Lines2d.AddBy2Points"
9320: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
9321: stepName = "profile3.SetAxisOfRevolution"
9322: axis7 = profile3.SetAxisOfRevolution(axisline6)
9323: stepName = "profile3.End"
9324: validation8 = profile3.[End](12)
9325: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9326: stepName = "profile3.Visible"
9327: profile3.Visible = False
9328: stepName = "helpers.BodyVolume"
9329: volume9 = BodyVolume(doc)
9330: stepName = "doc.Models.AddFiniteBaseHelix"
9331: array162 = TypedArray("Profile", New Object() {profile3})
9332: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array162, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
9333: stepName = "helpers.CheckFeature"
9334: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10b"
9336: stepName = "helpers.BasePlane"
9337: plane1 = BasePlane(doc, "XY")
9338: stepName = "doc.ProfileSets.Add"
9339: ps2 = doc.ProfileSets.Add()
9340: stepName = "ps2.Profiles.Add"
9341: profile3 = ps2.Profiles.Add(plane1)
9342: stepName = "profile3.Circles2d.AddByCenterRadius"
9343: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
9344: stepName = "profile3.Relations2d.AddFix"
9345: profile3.Relations2d.AddFix(circle4)
9346: stepName = "profile3.Dimensions.Constraint"
9347: profile3.Dimensions.Constraint = False
9348: stepName = "profile3.Dimensions.AddCircularDiameter"
9349: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
9350: stepName = "profile3.Lines2d.AddBy2Points"
9351: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
9352: stepName = "profile3.SetAxisOfRevolution"
9353: axis7 = profile3.SetAxisOfRevolution(axisline6)
9354: stepName = "profile3.End"
9355: validation8 = profile3.[End](12)
9356: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9357: stepName = "profile3.Visible"
9358: profile3.Visible = False
9359: stepName = "helpers.BodyVolume"
9360: volume9 = BodyVolume(doc)
9361: stepName = "doc.Models.AddFiniteBaseHelix"
9362: array163 = TypedArray("Profile", New Object() {profile3})
9363: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igEnd"), 1, array163, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
9364: stepName = "helpers.CheckFeature"
9365: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10c"
9367: stepName = "helpers.BasePlane"
9368: plane1 = BasePlane(doc, "XY")
9369: stepName = "doc.ProfileSets.Add"
9370: ps2 = doc.ProfileSets.Add()
9371: stepName = "ps2.Profiles.Add"
9372: profile3 = ps2.Profiles.Add(plane1)
9373: stepName = "profile3.Circles2d.AddByCenterRadius"
9374: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
9375: stepName = "profile3.Relations2d.AddFix"
9376: profile3.Relations2d.AddFix(circle4)
9377: stepName = "profile3.Dimensions.Constraint"
9378: profile3.Dimensions.Constraint = False
9379: stepName = "profile3.Dimensions.AddCircularDiameter"
9380: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
9381: stepName = "profile3.Lines2d.AddBy2Points"
9382: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
9383: stepName = "profile3.SetAxisOfRevolution"
9384: axis7 = profile3.SetAxisOfRevolution(axisline6)
9385: stepName = "profile3.End"
9386: validation8 = profile3.[End](12)
9387: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9388: stepName = "profile3.Visible"
9389: profile3.Visible = False
9390: stepName = "helpers.BodyVolume"
9391: volume9 = BodyVolume(doc)
9392: stepName = "doc.Models.AddFiniteBaseHelix"
9393: array164 = TypedArray("Profile", New Object() {profile3})
9394: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array164, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igLeft"))
9395: stepName = "helpers.CheckFeature"
9396: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10d"
9398: stepName = "helpers.BasePlane"
9399: plane1 = BasePlane(doc, "XY")
9400: stepName = "doc.ProfileSets.Add"
9401: ps2 = doc.ProfileSets.Add()
9402: stepName = "ps2.Profiles.Add"
9403: profile3 = ps2.Profiles.Add(plane1)
9404: stepName = "profile3.Circles2d.AddByCenterRadius"
9405: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
9406: stepName = "profile3.Relations2d.AddFix"
9407: profile3.Relations2d.AddFix(circle4)
9408: stepName = "profile3.Dimensions.Constraint"
9409: profile3.Dimensions.Constraint = False
9410: stepName = "profile3.Dimensions.AddCircularDiameter"
9411: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
9412: stepName = "profile3.Lines2d.AddBy2Points"
9413: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
9414: stepName = "profile3.SetAxisOfRevolution"
9415: axis7 = profile3.SetAxisOfRevolution(axisline6)
9416: stepName = "profile3.End"
9417: validation8 = profile3.[End](12)
9418: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9419: stepName = "profile3.Visible"
9420: profile3.Visible = False
9421: stepName = "helpers.BodyVolume"
9422: volume9 = BodyVolume(doc)
9423: stepName = "doc.Models.AddFiniteBaseHelix"
9424: array165 = TypedArray("Profile", New Object() {profile3})
9425: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array165, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
9426: stepName = "helpers.CheckFeature"
9427: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10e"
9429: stepName = "helpers.BasePlane"
9430: plane1 = BasePlane(doc, "XY")
9431: stepName = "doc.ProfileSets.Add"
9432: ps2 = doc.ProfileSets.Add()
9433: stepName = "ps2.Profiles.Add"
9434: profile3 = ps2.Profiles.Add(plane1)
9435: stepName = "profile3.Circles2d.AddByCenterRadius"
9436: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
9437: stepName = "profile3.Relations2d.AddFix"
9438: profile3.Relations2d.AddFix(circle4)
9439: stepName = "profile3.Dimensions.Constraint"
9440: profile3.Dimensions.Constraint = False
9441: stepName = "profile3.Dimensions.AddCircularDiameter"
9442: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
9443: stepName = "profile3.Lines2d.AddBy2Points"
9444: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
9445: stepName = "profile3.SetAxisOfRevolution"
9446: axis7 = profile3.SetAxisOfRevolution(axisline6)
9447: stepName = "profile3.End"
9448: validation8 = profile3.[End](12)
9449: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9450: stepName = "profile3.Visible"
9451: profile3.Visible = False
9452: stepName = "helpers.BodyVolume"
9453: volume9 = BodyVolume(doc)
9454: stepName = "doc.Models.AddFiniteBaseHelix"
9455: array166 = TypedArray("Profile", New Object() {profile3})
9456: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array166, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4.0, ApiConstant("FeaturePropertyConstants", "igRight"))
9457: stepName = "helpers.CheckFeature"
9458: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10g"
9460: stepName = "helpers.BasePlane"
9461: plane1 = BasePlane(doc, "XY")
9462: stepName = "doc.ProfileSets.Add"
9463: ps2 = doc.ProfileSets.Add()
9464: stepName = "ps2.Profiles.Add"
9465: profile3 = ps2.Profiles.Add(plane1)
9466: stepName = "profile3.Circles2d.AddByCenterRadius"
9467: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.008, -0.006, 0.0, 0), Coordinate(profile3, 0.008, -0.006, 0.0, 1), 0.001)
9468: stepName = "profile3.Relations2d.AddFix"
9469: profile3.Relations2d.AddFix(circle4)
9470: stepName = "profile3.Dimensions.Constraint"
9471: profile3.Dimensions.Constraint = False
9472: stepName = "profile3.Dimensions.AddCircularDiameter"
9473: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
9474: stepName = "profile3.Lines2d.AddBy2Points"
9475: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.04, 0.0, 0), Coordinate(profile3, 0.03, 0.04, 0.0, 1))
9476: stepName = "profile3.ToggleConstruction"
9477: profile3.ToggleConstruction(line6)
9478: stepName = "profile3.Relations2d.AddFix"
9479: profile3.Relations2d.AddFix(line6)
9480: stepName = "profile3.SetAxisOfRevolution"
9481: axis7 = profile3.SetAxisOfRevolution(line6)
9482: stepName = "profile3.End"
9483: validation8 = profile3.[End](1)
9484: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9485: stepName = "profile3.Visible"
9486: profile3.Visible = False
9487: stepName = "helpers.BodyVolume"
9488: volume9 = BodyVolume(doc)
9489: stepName = "doc.Models.AddFiniteBaseHelix"
9490: array167 = TypedArray("Profile", New Object() {profile3})
9491: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array167, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
9492: stepName = "helpers.CheckFeature"
9493: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X11a"
9495: stepName = "helpers.BasePlane"
9496: plane1 = BasePlane(doc, "XY")
9497: stepName = "doc.ProfileSets.Add"
9498: ps2 = doc.ProfileSets.Add()
9499: stepName = "ps2.Profiles.Add"
9500: profile3 = ps2.Profiles.Add(plane1)
9501: stepName = "profile3.Lines2d.AddBy2Points"
9502: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
9503: stepName = "profile3.Dimensions.Constraint"
9504: profile3.Dimensions.Constraint = False
9505: stepName = "profile3.Dimensions.AddLength"
9506: dimension5 = profile3.Dimensions.AddLength(line4)
9507: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
9508: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
9509: stepName = "profile3.Dimensions.Constraint"
9510: profile3.Dimensions.Constraint = False
9511: stepName = "profile3.Dimensions.AddCircularDiameter"
9512: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
9513: stepName = "profile3.Relations2d.AddKeypoint"
9514: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
9515: stepName = "profile3.Relations2d.AddFix"
9516: profile3.Relations2d.AddFix(line4)
9517: stepName = "profile3.End"
9518: validation8 = profile3.[End](12)
9519: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9520: stepName = "profile3.Visible"
9521: profile3.Visible = False
9522: stepName = "helpers.BodyVolume"
9523: volume9 = BodyVolume(doc)
9524: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9525: array168 = TypedArray("Profile", New Object() {profile3})
9526: model = doc.Models.AddFiniteExtrudedProtrusion(1, array168, PlaneSide(plane1, 2, 2), 0.03)
9527: stepName = "helpers.CheckFeature"
9528: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9529: stepName = "model.ExtrudedProtrusions.Item"
9530: feature10 = model.ExtrudedProtrusions.Item(1)
9531: stepName = "helpers.BasePlane"
9532: plane11 = BasePlane(doc, "XZ")
9533: stepName = "doc.RefPlanes.AddParallelByDistance"
9534: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 1, 2))
9535: stepName = "doc.ProfileSets.Add"
9536: ps13 = doc.ProfileSets.Add()
9537: stepName = "ps13.Profiles.Add"
9538: profile14 = ps13.Profiles.Add(plane12)
9539: stepName = "profile14.Lines2d.AddBy2Points"
9540: line15 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1))
9541: stepName = "profile14.Lines2d.AddBy2Points"
9542: line16 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1))
9543: stepName = "profile14.Lines2d.AddBy2Points"
9544: line17 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1))
9545: stepName = "profile14.Lines2d.AddBy2Points"
9546: line18 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1))
9547: stepName = "profile14.Relations2d.AddKeypoint"
9548: profile14.Relations2d.AddKeypoint(line15, 1, line16, 0)
9549: stepName = "profile14.Relations2d.AddKeypoint"
9550: profile14.Relations2d.AddKeypoint(line16, 1, line17, 0)
9551: stepName = "profile14.Relations2d.AddKeypoint"
9552: profile14.Relations2d.AddKeypoint(line17, 1, line18, 0)
9553: stepName = "profile14.Relations2d.AddKeypoint"
9554: profile14.Relations2d.AddKeypoint(line18, 1, line15, 0)
9555: stepName = "profile14.Relations2d.AddFix"
9556: profile14.Relations2d.AddFix(line15)
9557: stepName = "profile14.Relations2d.AddFix"
9558: profile14.Relations2d.AddFix(line17)
9559: stepName = "profile14.Dimensions.Constraint"
9560: profile14.Dimensions.Constraint = False
9561: stepName = "profile14.Dimensions.AddLength"
9562: dimension19 = profile14.Dimensions.AddLength(line15)
9563: stepName = "profile14.Dimensions.AddLength"
9564: dimension20 = profile14.Dimensions.AddLength(line16)
9565: stepName = "profile14.End"
9566: validation21 = profile14.[End](12)
9567: If CInt(validation21) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation21))
9568: stepName = "profile14.Visible"
9569: profile14.Visible = False
9570: stepName = "helpers.FaceAt"
9571: face23 = FaceAt(model, 0.0, 0.01, 0.015, 0, 1, 0)
9572: stepName = "helpers.FromToFace"
9573: feature22 = FromToFace(model, "ExtrudedProtrusions", profile14, plane12, face23, PlaneSide(plane12, 1, 1))
            Case "X11b"
9575: stepName = "helpers.BasePlane"
9576: plane1 = BasePlane(doc, "XY")
9577: stepName = "doc.ProfileSets.Add"
9578: ps2 = doc.ProfileSets.Add()
9579: stepName = "ps2.Profiles.Add"
9580: profile3 = ps2.Profiles.Add(plane1)
9581: stepName = "profile3.Lines2d.AddBy2Points"
9582: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
9583: stepName = "profile3.Dimensions.Constraint"
9584: profile3.Dimensions.Constraint = False
9585: stepName = "profile3.Dimensions.AddLength"
9586: dimension5 = profile3.Dimensions.AddLength(line4)
9587: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
9588: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
9589: stepName = "profile3.Dimensions.Constraint"
9590: profile3.Dimensions.Constraint = False
9591: stepName = "profile3.Dimensions.AddCircularDiameter"
9592: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
9593: stepName = "profile3.Relations2d.AddKeypoint"
9594: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
9595: stepName = "profile3.Relations2d.AddFix"
9596: profile3.Relations2d.AddFix(line4)
9597: stepName = "profile3.End"
9598: validation8 = profile3.[End](12)
9599: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9600: stepName = "profile3.Visible"
9601: profile3.Visible = False
9602: stepName = "helpers.BodyVolume"
9603: volume9 = BodyVolume(doc)
9604: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9605: array169 = TypedArray("Profile", New Object() {profile3})
9606: model = doc.Models.AddFiniteExtrudedProtrusion(1, array169, PlaneSide(plane1, 2, 2), 0.03)
9607: stepName = "helpers.CheckFeature"
9608: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9609: stepName = "model.ExtrudedProtrusions.Item"
9610: feature10 = model.ExtrudedProtrusions.Item(1)
9611: stepName = "helpers.BasePlane"
9612: plane11 = BasePlane(doc, "XZ")
9613: stepName = "doc.RefPlanes.AddParallelByDistance"
9614: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 1, 2))
9615: stepName = "doc.ProfileSets.Add"
9616: ps13 = doc.ProfileSets.Add()
9617: stepName = "ps13.Profiles.Add"
9618: profile14 = ps13.Profiles.Add(plane12)
9619: stepName = "profile14.Lines2d.AddBy2Points"
9620: line15 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1))
9621: stepName = "profile14.Lines2d.AddBy2Points"
9622: line16 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1))
9623: stepName = "profile14.Lines2d.AddBy2Points"
9624: line17 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1))
9625: stepName = "profile14.Lines2d.AddBy2Points"
9626: line18 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1))
9627: stepName = "profile14.Relations2d.AddKeypoint"
9628: profile14.Relations2d.AddKeypoint(line15, 1, line16, 0)
9629: stepName = "profile14.Relations2d.AddKeypoint"
9630: profile14.Relations2d.AddKeypoint(line16, 1, line17, 0)
9631: stepName = "profile14.Relations2d.AddKeypoint"
9632: profile14.Relations2d.AddKeypoint(line17, 1, line18, 0)
9633: stepName = "profile14.Relations2d.AddKeypoint"
9634: profile14.Relations2d.AddKeypoint(line18, 1, line15, 0)
9635: stepName = "profile14.Relations2d.AddFix"
9636: profile14.Relations2d.AddFix(line15)
9637: stepName = "profile14.Relations2d.AddFix"
9638: profile14.Relations2d.AddFix(line17)
9639: stepName = "profile14.Dimensions.Constraint"
9640: profile14.Dimensions.Constraint = False
9641: stepName = "profile14.Dimensions.AddLength"
9642: dimension19 = profile14.Dimensions.AddLength(line15)
9643: stepName = "profile14.Dimensions.AddLength"
9644: dimension20 = profile14.Dimensions.AddLength(line16)
9645: stepName = "profile14.End"
9646: validation21 = profile14.[End](12)
9647: If CInt(validation21) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation21))
9648: stepName = "profile14.Visible"
9649: profile14.Visible = False
9650: stepName = "helpers.FaceAt"
9651: face23 = FaceAt(model, 0.0, 0.0, 0.015, 0, -1, 0)
9652: stepName = "helpers.FromToFace"
9653: feature22 = FromToFace(model, "ExtrudedProtrusions", profile14, plane12, face23, PlaneSide(plane12, 1, 1))
            Case "X12a"
9655: stepName = "helpers.BasePlane"
9656: plane1 = BasePlane(doc, "XY")
9657: stepName = "doc.ProfileSets.Add"
9658: ps2 = doc.ProfileSets.Add()
9659: stepName = "ps2.Profiles.Add"
9660: profile3 = ps2.Profiles.Add(plane1)
9661: stepName = "profile3.Lines2d.AddBy2Points"
9662: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
9663: stepName = "profile3.Lines2d.AddBy2Points"
9664: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
9665: stepName = "profile3.Lines2d.AddBy2Points"
9666: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
9667: stepName = "profile3.Lines2d.AddBy2Points"
9668: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
9669: stepName = "profile3.Relations2d.AddKeypoint"
9670: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
9671: stepName = "profile3.Relations2d.AddKeypoint"
9672: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
9673: stepName = "profile3.Relations2d.AddKeypoint"
9674: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
9675: stepName = "profile3.Relations2d.AddKeypoint"
9676: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
9677: stepName = "profile3.Relations2d.AddFix"
9678: profile3.Relations2d.AddFix(line4)
9679: stepName = "profile3.Relations2d.AddFix"
9680: profile3.Relations2d.AddFix(line6)
9681: stepName = "profile3.Dimensions.Constraint"
9682: profile3.Dimensions.Constraint = False
9683: stepName = "profile3.Dimensions.AddLength"
9684: dimension8 = profile3.Dimensions.AddLength(line4)
9685: stepName = "profile3.Dimensions.AddLength"
9686: dimension9 = profile3.Dimensions.AddLength(line5)
9687: stepName = "profile3.End"
9688: validation10 = profile3.[End](12)
9689: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
9690: stepName = "profile3.Visible"
9691: profile3.Visible = False
9692: stepName = "helpers.BodyVolume"
9693: volume11 = BodyVolume(doc)
9694: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9695: array170 = TypedArray("Profile", New Object() {profile3})
9696: model = doc.Models.AddFiniteExtrudedProtrusion(1, array170, PlaneSide(plane1, 2, 2), 0.005)
9697: stepName = "helpers.CheckFeature"
9698: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9699: stepName = "model.ExtrudedProtrusions.Item"
9700: feature12 = model.ExtrudedProtrusions.Item(1)
9701: stepName = "helpers.FaceAt"
9702: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
9703: stepName = "doc.RefPlanes.AddParallelByDistance"
9704: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
9705: stepName = "doc.ProfileSets.Add"
9706: ps15 = doc.ProfileSets.Add()
9707: stepName = "ps15.Profiles.Add"
9708: profile16 = ps15.Profiles.Add(plane14)
9709: stepName = "profile16.Holes2d.Add"
9710: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
9711: stepName = "profile16.End"
9712: validation18 = profile16.[End](1)
9713: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
9714: stepName = "profile16.Visible"
9715: profile16.Visible = False
9716: stepName = "doc.HoleDataCollection.Add"
9717: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
9718: stepName = "helpers.BodyVolume"
9719: volume21 = BodyVolume(doc)
9720: stepName = "model.Holes.AddThroughAll"
9721: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
9722: stepName = "helpers.CheckFeature"
9723: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
9724: stepName = "helpers.BasePlane"
9725: plane22 = BasePlane(doc, "XY")
9726: stepName = "helpers.BodyVolume"
9727: volume24 = BodyVolume(doc)
9728: stepName = "model.Patterns.AddByRectangular"
9729: array171 = TypedArray("Hole", New Object() {hole20})
9730: pattern23 = model.Patterns.AddByRectangular(1, array171, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
9731: stepName = "helpers.CheckFeature"
9732: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "X12b"
9734: stepName = "helpers.BasePlane"
9735: plane1 = BasePlane(doc, "XY")
9736: stepName = "doc.ProfileSets.Add"
9737: ps2 = doc.ProfileSets.Add()
9738: stepName = "ps2.Profiles.Add"
9739: profile3 = ps2.Profiles.Add(plane1)
9740: stepName = "profile3.Lines2d.AddBy2Points"
9741: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
9742: stepName = "profile3.Lines2d.AddBy2Points"
9743: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
9744: stepName = "profile3.Lines2d.AddBy2Points"
9745: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
9746: stepName = "profile3.Lines2d.AddBy2Points"
9747: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
9748: stepName = "profile3.Relations2d.AddKeypoint"
9749: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
9750: stepName = "profile3.Relations2d.AddKeypoint"
9751: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
9752: stepName = "profile3.Relations2d.AddKeypoint"
9753: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
9754: stepName = "profile3.Relations2d.AddKeypoint"
9755: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
9756: stepName = "profile3.Relations2d.AddFix"
9757: profile3.Relations2d.AddFix(line4)
9758: stepName = "profile3.Relations2d.AddFix"
9759: profile3.Relations2d.AddFix(line6)
9760: stepName = "profile3.Dimensions.Constraint"
9761: profile3.Dimensions.Constraint = False
9762: stepName = "profile3.Dimensions.AddLength"
9763: dimension8 = profile3.Dimensions.AddLength(line4)
9764: stepName = "profile3.Dimensions.AddLength"
9765: dimension9 = profile3.Dimensions.AddLength(line5)
9766: stepName = "profile3.End"
9767: validation10 = profile3.[End](12)
9768: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
9769: stepName = "profile3.Visible"
9770: profile3.Visible = False
9771: stepName = "helpers.BodyVolume"
9772: volume11 = BodyVolume(doc)
9773: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9774: array172 = TypedArray("Profile", New Object() {profile3})
9775: model = doc.Models.AddFiniteExtrudedProtrusion(1, array172, PlaneSide(plane1, 2, 2), 0.005)
9776: stepName = "helpers.CheckFeature"
9777: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9778: stepName = "model.ExtrudedProtrusions.Item"
9779: feature12 = model.ExtrudedProtrusions.Item(1)
9780: stepName = "helpers.FaceAt"
9781: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
9782: stepName = "doc.RefPlanes.AddParallelByDistance"
9783: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
9784: stepName = "doc.ProfileSets.Add"
9785: ps15 = doc.ProfileSets.Add()
9786: stepName = "ps15.Profiles.Add"
9787: profile16 = ps15.Profiles.Add(plane14)
9788: stepName = "profile16.Holes2d.Add"
9789: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
9790: stepName = "profile16.End"
9791: validation18 = profile16.[End](1)
9792: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
9793: stepName = "profile16.Visible"
9794: profile16.Visible = False
9795: stepName = "doc.HoleDataCollection.Add"
9796: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
9797: stepName = "helpers.BodyVolume"
9798: volume21 = BodyVolume(doc)
9799: stepName = "model.Holes.AddThroughAll"
9800: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
9801: stepName = "helpers.CheckFeature"
9802: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
9803: stepName = "helpers.BasePlane"
9804: plane22 = BasePlane(doc, "XY")
9805: stepName = "helpers.BodyVolume"
9806: volume24 = BodyVolume(doc)
9807: stepName = "model.Patterns.AddByRectangular"
9808: array173 = TypedArray("Hole", New Object() {hole20})
9809: pattern23 = model.Patterns.AddByRectangular(1, array173, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 5)
9810: stepName = "helpers.CheckFeature"
9811: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
9812: stepName = "helpers.CheckHolePattern"
9813: CheckHolePattern(model, 0.004, -0.02, 0.0, 0.0, 0.01)
            Case "X12c"
9815: stepName = "helpers.BasePlane"
9816: plane1 = BasePlane(doc, "XY")
9817: stepName = "doc.ProfileSets.Add"
9818: ps2 = doc.ProfileSets.Add()
9819: stepName = "ps2.Profiles.Add"
9820: profile3 = ps2.Profiles.Add(plane1)
9821: stepName = "profile3.Lines2d.AddBy2Points"
9822: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
9823: stepName = "profile3.Lines2d.AddBy2Points"
9824: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
9825: stepName = "profile3.Lines2d.AddBy2Points"
9826: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
9827: stepName = "profile3.Lines2d.AddBy2Points"
9828: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
9829: stepName = "profile3.Relations2d.AddKeypoint"
9830: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
9831: stepName = "profile3.Relations2d.AddKeypoint"
9832: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
9833: stepName = "profile3.Relations2d.AddKeypoint"
9834: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
9835: stepName = "profile3.Relations2d.AddKeypoint"
9836: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
9837: stepName = "profile3.Relations2d.AddFix"
9838: profile3.Relations2d.AddFix(line4)
9839: stepName = "profile3.Relations2d.AddFix"
9840: profile3.Relations2d.AddFix(line6)
9841: stepName = "profile3.Dimensions.Constraint"
9842: profile3.Dimensions.Constraint = False
9843: stepName = "profile3.Dimensions.AddLength"
9844: dimension8 = profile3.Dimensions.AddLength(line4)
9845: stepName = "profile3.Dimensions.AddLength"
9846: dimension9 = profile3.Dimensions.AddLength(line5)
9847: stepName = "profile3.End"
9848: validation10 = profile3.[End](12)
9849: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
9850: stepName = "profile3.Visible"
9851: profile3.Visible = False
9852: stepName = "helpers.BodyVolume"
9853: volume11 = BodyVolume(doc)
9854: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9855: array174 = TypedArray("Profile", New Object() {profile3})
9856: model = doc.Models.AddFiniteExtrudedProtrusion(1, array174, PlaneSide(plane1, 2, 2), 0.005)
9857: stepName = "helpers.CheckFeature"
9858: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9859: stepName = "model.ExtrudedProtrusions.Item"
9860: feature12 = model.ExtrudedProtrusions.Item(1)
9861: stepName = "helpers.FaceAt"
9862: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
9863: stepName = "doc.RefPlanes.AddParallelByDistance"
9864: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
9865: stepName = "doc.ProfileSets.Add"
9866: ps15 = doc.ProfileSets.Add()
9867: stepName = "ps15.Profiles.Add"
9868: profile16 = ps15.Profiles.Add(plane14)
9869: stepName = "profile16.Holes2d.Add"
9870: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
9871: stepName = "profile16.End"
9872: validation18 = profile16.[End](1)
9873: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
9874: stepName = "profile16.Visible"
9875: profile16.Visible = False
9876: stepName = "doc.HoleDataCollection.Add"
9877: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
9878: stepName = "helpers.BodyVolume"
9879: volume21 = BodyVolume(doc)
9880: stepName = "model.Holes.AddThroughAll"
9881: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
9882: stepName = "helpers.CheckFeature"
9883: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
9884: stepName = "helpers.BasePlane"
9885: plane22 = BasePlane(doc, "XY")
9886: stepName = "helpers.BodyVolume"
9887: volume24 = BodyVolume(doc)
9888: stepName = "model.Patterns.AddByRectangular"
9889: array175 = TypedArray("Hole", New Object() {hole20})
9890: pattern23 = model.Patterns.AddByRectangular(1, array175, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 2)
9891: stepName = "helpers.CheckFeature"
9892: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
9893: stepName = "helpers.CheckHolePattern"
9894: CheckHolePattern(model, 0.004, 0.0, 0.02, -0.01, 0.0)
            Case "X13a"
9896: stepName = "helpers.BasePlane"
9897: plane1 = BasePlane(doc, "XZ")
9898: stepName = "doc.ProfileSets.Add"
9899: ps2 = doc.ProfileSets.Add()
9900: stepName = "ps2.Profiles.Add"
9901: profile3 = ps2.Profiles.Add(plane1)
9902: stepName = "profile3.Lines2d.AddBy2Points"
9903: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
9904: stepName = "profile3.Lines2d.AddBy2Points"
9905: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
9906: stepName = "profile3.Lines2d.AddBy2Points"
9907: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
9908: stepName = "profile3.Lines2d.AddBy2Points"
9909: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
9910: stepName = "profile3.Relations2d.AddKeypoint"
9911: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
9912: stepName = "profile3.Relations2d.AddKeypoint"
9913: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
9914: stepName = "profile3.Relations2d.AddKeypoint"
9915: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
9916: stepName = "profile3.Relations2d.AddKeypoint"
9917: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
9918: stepName = "profile3.Relations2d.AddFix"
9919: profile3.Relations2d.AddFix(line4)
9920: stepName = "profile3.Relations2d.AddFix"
9921: profile3.Relations2d.AddFix(line6)
9922: stepName = "profile3.Dimensions.Constraint"
9923: profile3.Dimensions.Constraint = False
9924: stepName = "profile3.Dimensions.AddLength"
9925: dimension8 = profile3.Dimensions.AddLength(line4)
9926: stepName = "profile3.Dimensions.AddLength"
9927: dimension9 = profile3.Dimensions.AddLength(line5)
9928: stepName = "profile3.End"
9929: validation10 = profile3.[End](12)
9930: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
9931: stepName = "profile3.Visible"
9932: profile3.Visible = False
9933: stepName = "profile3.Lines2d.AddBy2Points"
9934: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
9935: stepName = "profile3.SetAxisOfRevolution"
9936: axis12 = profile3.SetAxisOfRevolution(axisline11)
9937: stepName = "helpers.BodyVolume"
9938: volume13 = BodyVolume(doc)
9939: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
9940: array176 = TypedArray("Profile", New Object() {profile3})
9941: model = doc.Models.AddFiniteRevolvedProtrusion(1, array176, axis12, 2, 4.71238898038469)
9942: stepName = "helpers.CheckFeature"
9943: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
9944: stepName = "model.RevolvedProtrusions.Item"
9945: feature14 = model.RevolvedProtrusions.Item(1)
            Case "X13b"
9947: stepName = "helpers.BasePlane"
9948: plane1 = BasePlane(doc, "XZ")
9949: stepName = "doc.ProfileSets.Add"
9950: ps2 = doc.ProfileSets.Add()
9951: stepName = "ps2.Profiles.Add"
9952: profile3 = ps2.Profiles.Add(plane1)
9953: stepName = "profile3.Lines2d.AddBy2Points"
9954: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
9955: stepName = "profile3.Lines2d.AddBy2Points"
9956: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
9957: stepName = "profile3.Lines2d.AddBy2Points"
9958: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
9959: stepName = "profile3.Lines2d.AddBy2Points"
9960: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
9961: stepName = "profile3.Relations2d.AddKeypoint"
9962: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
9963: stepName = "profile3.Relations2d.AddKeypoint"
9964: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
9965: stepName = "profile3.Relations2d.AddKeypoint"
9966: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
9967: stepName = "profile3.Relations2d.AddKeypoint"
9968: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
9969: stepName = "profile3.Relations2d.AddFix"
9970: profile3.Relations2d.AddFix(line4)
9971: stepName = "profile3.Relations2d.AddFix"
9972: profile3.Relations2d.AddFix(line6)
9973: stepName = "profile3.Dimensions.Constraint"
9974: profile3.Dimensions.Constraint = False
9975: stepName = "profile3.Dimensions.AddLength"
9976: dimension8 = profile3.Dimensions.AddLength(line4)
9977: stepName = "profile3.Dimensions.AddLength"
9978: dimension9 = profile3.Dimensions.AddLength(line5)
9979: stepName = "profile3.End"
9980: validation10 = profile3.[End](12)
9981: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
9982: stepName = "profile3.Visible"
9983: profile3.Visible = False
9984: stepName = "profile3.Lines2d.AddBy2Points"
9985: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
9986: stepName = "profile3.SetAxisOfRevolution"
9987: axis12 = profile3.SetAxisOfRevolution(axisline11)
9988: stepName = "helpers.BodyVolume"
9989: volume13 = BodyVolume(doc)
9990: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
9991: array177 = TypedArray("Profile", New Object() {profile3})
9992: model = doc.Models.AddFiniteRevolvedProtrusion(1, array177, axis12, 1, 4.71238898038469)
9993: stepName = "helpers.CheckFeature"
9994: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
9995: stepName = "model.RevolvedProtrusions.Item"
9996: feature14 = model.RevolvedProtrusions.Item(1)
            Case "X14a"
9998: stepName = "helpers.BasePlane"
9999: plane1 = BasePlane(doc, "XY")
10000: stepName = "doc.ProfileSets.Add"
10001: ps2 = doc.ProfileSets.Add()
10002: stepName = "ps2.Profiles.Add"
10003: profile3 = ps2.Profiles.Add(plane1)
10004: stepName = "profile3.Lines2d.AddBy2Points"
10005: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
10006: stepName = "profile3.Lines2d.AddBy2Points"
10007: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
10008: stepName = "profile3.Lines2d.AddBy2Points"
10009: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
10010: stepName = "profile3.Lines2d.AddBy2Points"
10011: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
10012: stepName = "profile3.Relations2d.AddKeypoint"
10013: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10014: stepName = "profile3.Relations2d.AddKeypoint"
10015: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10016: stepName = "profile3.Relations2d.AddKeypoint"
10017: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10018: stepName = "profile3.Relations2d.AddKeypoint"
10019: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10020: stepName = "profile3.Relations2d.AddFix"
10021: profile3.Relations2d.AddFix(line4)
10022: stepName = "profile3.Relations2d.AddFix"
10023: profile3.Relations2d.AddFix(line6)
10024: stepName = "profile3.Dimensions.Constraint"
10025: profile3.Dimensions.Constraint = False
10026: stepName = "profile3.Dimensions.AddLength"
10027: dimension8 = profile3.Dimensions.AddLength(line4)
10028: stepName = "profile3.Dimensions.AddLength"
10029: dimension9 = profile3.Dimensions.AddLength(line5)
10030: stepName = "profile3.End"
10031: validation10 = profile3.[End](12)
10032: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10033: stepName = "profile3.Visible"
10034: profile3.Visible = False
10035: stepName = "helpers.BodyVolume"
10036: volume11 = BodyVolume(doc)
10037: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10038: array178 = TypedArray("Profile", New Object() {profile3})
10039: model = doc.Models.AddFiniteExtrudedProtrusion(1, array178, PlaneSide(plane1, 2, 2), 0.01)
10040: stepName = "helpers.CheckFeature"
10041: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10042: stepName = "model.ExtrudedProtrusions.Item"
10043: feature12 = model.ExtrudedProtrusions.Item(1)
10044: stepName = "helpers.FaceAt"
10045: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
10046: stepName = "doc.RefPlanes.AddParallelByDistance"
10047: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
10048: stepName = "doc.ProfileSets.Add"
10049: ps15 = doc.ProfileSets.Add()
10050: stepName = "ps15.Profiles.Add"
10051: profile16 = ps15.Profiles.Add(plane14)
10052: stepName = "profile16.Lines2d.AddBy2Points"
10053: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
10054: stepName = "profile16.Lines2d.AddBy2Points"
10055: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
10056: stepName = "profile16.Lines2d.AddBy2Points"
10057: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
10058: stepName = "profile16.Lines2d.AddBy2Points"
10059: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
10060: stepName = "profile16.Relations2d.AddKeypoint"
10061: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
10062: stepName = "profile16.Relations2d.AddKeypoint"
10063: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
10064: stepName = "profile16.Relations2d.AddKeypoint"
10065: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
10066: stepName = "profile16.Relations2d.AddKeypoint"
10067: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
10068: stepName = "profile16.Relations2d.AddFix"
10069: profile16.Relations2d.AddFix(line17)
10070: stepName = "profile16.Relations2d.AddFix"
10071: profile16.Relations2d.AddFix(line19)
10072: stepName = "profile16.Dimensions.Constraint"
10073: profile16.Dimensions.Constraint = False
10074: stepName = "profile16.Dimensions.AddLength"
10075: dimension21 = profile16.Dimensions.AddLength(line17)
10076: stepName = "profile16.Dimensions.AddLength"
10077: dimension22 = profile16.Dimensions.AddLength(line18)
10078: stepName = "profile16.End"
10079: validation23 = profile16.[End](1)
10080: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
10081: stepName = "profile16.Visible"
10082: profile16.Visible = False
10083: stepName = "helpers.BodyVolume"
10084: volume25 = BodyVolume(doc)
10085: stepName = "model.ExtrudedProtrusions.AddFinite"
10086: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
10087: stepName = "helpers.CheckFeature"
10088: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
10089: stepName = "helpers.EdgeAt"
10090: edge26 = EdgeAt(model, -0.0025, 0.0175, 0.0025, 1)
10091: stepName = "helpers.EdgeAt"
10092: edge27 = EdgeAt(model, -0.0025, 0.0175, 0.0075, 1)
10093: stepName = "helpers.EdgeAt"
10094: edge28 = EdgeAt(model, 0.0025, 0.0175, 0.0025, 1)
10095: stepName = "helpers.EdgeAt"
10096: edge29 = EdgeAt(model, 0.0025, 0.0175, 0.0075, 1)
10097: stepName = "helpers.BodyVolume"
10098: volume31 = BodyVolume(doc)
10099: stepName = "model.Rounds.Add"
10100: array179 = TypedArray("Edge", New Object() {edge26, edge27, edge28, edge29})
10101: array180 = TypedArray("Double", New Object() {0.001, 0.001, 0.001, 0.001})
10102: round30 = model.Rounds.Add(4, array179, array180)
10103: stepName = "helpers.CheckFeature"
10104: CheckFeature(doc, round30, volume31, "change", "model.Rounds.Add", False)
10105: stepName = "helpers.BasePlane"
10106: plane32 = BasePlane(doc, "XZ")
10107: stepName = "helpers.BodyVolume"
10108: volume34 = BodyVolume(doc)
10109: stepName = "model.MirrorCopies.Add"
10110: array181 = TypedArray("Object", New Object() {feature24, round30})
10111: mirror33 = model.MirrorCopies.Add(plane32, 2, array181)
10112: stepName = "helpers.CheckFeature"
10113: CheckFeature(doc, mirror33, volume34, "change", "model.MirrorCopies.Add", False)
            Case "X14b"
10115: stepName = "helpers.BasePlane"
10116: plane1 = BasePlane(doc, "XY")
10117: stepName = "doc.ProfileSets.Add"
10118: ps2 = doc.ProfileSets.Add()
10119: stepName = "ps2.Profiles.Add"
10120: profile3 = ps2.Profiles.Add(plane1)
10121: stepName = "profile3.Lines2d.AddBy2Points"
10122: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
10123: stepName = "profile3.Lines2d.AddBy2Points"
10124: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
10125: stepName = "profile3.Lines2d.AddBy2Points"
10126: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
10127: stepName = "profile3.Lines2d.AddBy2Points"
10128: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
10129: stepName = "profile3.Relations2d.AddKeypoint"
10130: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10131: stepName = "profile3.Relations2d.AddKeypoint"
10132: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10133: stepName = "profile3.Relations2d.AddKeypoint"
10134: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10135: stepName = "profile3.Relations2d.AddKeypoint"
10136: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10137: stepName = "profile3.Relations2d.AddFix"
10138: profile3.Relations2d.AddFix(line4)
10139: stepName = "profile3.Relations2d.AddFix"
10140: profile3.Relations2d.AddFix(line6)
10141: stepName = "profile3.Dimensions.Constraint"
10142: profile3.Dimensions.Constraint = False
10143: stepName = "profile3.Dimensions.AddLength"
10144: dimension8 = profile3.Dimensions.AddLength(line4)
10145: stepName = "profile3.Dimensions.AddLength"
10146: dimension9 = profile3.Dimensions.AddLength(line5)
10147: stepName = "profile3.End"
10148: validation10 = profile3.[End](12)
10149: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10150: stepName = "profile3.Visible"
10151: profile3.Visible = False
10152: stepName = "helpers.BodyVolume"
10153: volume11 = BodyVolume(doc)
10154: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10155: array182 = TypedArray("Profile", New Object() {profile3})
10156: model = doc.Models.AddFiniteExtrudedProtrusion(1, array182, PlaneSide(plane1, 2, 2), 0.01)
10157: stepName = "helpers.CheckFeature"
10158: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10159: stepName = "model.ExtrudedProtrusions.Item"
10160: feature12 = model.ExtrudedProtrusions.Item(1)
10161: stepName = "helpers.FaceAt"
10162: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
10163: stepName = "doc.RefPlanes.AddParallelByDistance"
10164: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
10165: stepName = "doc.ProfileSets.Add"
10166: ps15 = doc.ProfileSets.Add()
10167: stepName = "ps15.Profiles.Add"
10168: profile16 = ps15.Profiles.Add(plane14)
10169: stepName = "profile16.Lines2d.AddBy2Points"
10170: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
10171: stepName = "profile16.Lines2d.AddBy2Points"
10172: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
10173: stepName = "profile16.Lines2d.AddBy2Points"
10174: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
10175: stepName = "profile16.Lines2d.AddBy2Points"
10176: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
10177: stepName = "profile16.Relations2d.AddKeypoint"
10178: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
10179: stepName = "profile16.Relations2d.AddKeypoint"
10180: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
10181: stepName = "profile16.Relations2d.AddKeypoint"
10182: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
10183: stepName = "profile16.Relations2d.AddKeypoint"
10184: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
10185: stepName = "profile16.Relations2d.AddFix"
10186: profile16.Relations2d.AddFix(line17)
10187: stepName = "profile16.Relations2d.AddFix"
10188: profile16.Relations2d.AddFix(line19)
10189: stepName = "profile16.Dimensions.Constraint"
10190: profile16.Dimensions.Constraint = False
10191: stepName = "profile16.Dimensions.AddLength"
10192: dimension21 = profile16.Dimensions.AddLength(line17)
10193: stepName = "profile16.Dimensions.AddLength"
10194: dimension22 = profile16.Dimensions.AddLength(line18)
10195: stepName = "profile16.End"
10196: validation23 = profile16.[End](1)
10197: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
10198: stepName = "profile16.Visible"
10199: profile16.Visible = False
10200: stepName = "helpers.BodyVolume"
10201: volume25 = BodyVolume(doc)
10202: stepName = "model.ExtrudedProtrusions.AddFinite"
10203: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
10204: stepName = "helpers.CheckFeature"
10205: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
10206: stepName = "helpers.EdgeAt"
10207: edge26 = EdgeAt(model, -0.0025, 0.0175, 0.0025, 1)
10208: stepName = "helpers.EdgeAt"
10209: edge27 = EdgeAt(model, -0.0025, 0.0175, 0.0075, 1)
10210: stepName = "helpers.EdgeAt"
10211: edge28 = EdgeAt(model, 0.0025, 0.0175, 0.0025, 1)
10212: stepName = "helpers.EdgeAt"
10213: edge29 = EdgeAt(model, 0.0025, 0.0175, 0.0075, 1)
10214: stepName = "helpers.BodyVolume"
10215: volume31 = BodyVolume(doc)
10216: stepName = "model.Rounds.Add"
10217: array183 = TypedArray("Edge", New Object() {edge26, edge27, edge28, edge29})
10218: array184 = TypedArray("Double", New Object() {0.001, 0.001, 0.001, 0.001})
10219: round30 = model.Rounds.Add(4, array183, array184)
10220: stepName = "helpers.CheckFeature"
10221: CheckFeature(doc, round30, volume31, "change", "model.Rounds.Add", False)
10222: stepName = "helpers.BasePlane"
10223: plane32 = BasePlane(doc, "XZ")
10224: stepName = "helpers.BodyVolume"
10225: volume34 = BodyVolume(doc)
10226: stepName = "model.MirrorCopies.Add"
10227: array185 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
10228: mirror33 = model.MirrorCopies.Add(plane32, 1, array185)
10229: stepName = "helpers.CheckFeature"
10230: CheckFeature(doc, mirror33, volume34, "add", "model.MirrorCopies.Add", False)
            Case "X15a"
10232: stepName = "helpers.BasePlane"
10233: plane1 = BasePlane(doc, "XY")
10234: stepName = "doc.ProfileSets.Add"
10235: ps2 = doc.ProfileSets.Add()
10236: stepName = "ps2.Profiles.Add"
10237: profile3 = ps2.Profiles.Add(plane1)
10238: stepName = "profile3.Lines2d.AddBy2Points"
10239: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
10240: stepName = "profile3.Lines2d.AddBy2Points"
10241: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
10242: stepName = "profile3.Lines2d.AddBy2Points"
10243: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
10244: stepName = "profile3.Lines2d.AddBy2Points"
10245: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
10246: stepName = "profile3.Relations2d.AddKeypoint"
10247: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10248: stepName = "profile3.Relations2d.AddKeypoint"
10249: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10250: stepName = "profile3.Relations2d.AddKeypoint"
10251: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10252: stepName = "profile3.Relations2d.AddKeypoint"
10253: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10254: stepName = "profile3.Relations2d.AddFix"
10255: profile3.Relations2d.AddFix(line4)
10256: stepName = "profile3.Relations2d.AddFix"
10257: profile3.Relations2d.AddFix(line6)
10258: stepName = "profile3.Dimensions.Constraint"
10259: profile3.Dimensions.Constraint = False
10260: stepName = "profile3.Dimensions.AddLength"
10261: dimension8 = profile3.Dimensions.AddLength(line4)
10262: stepName = "profile3.Dimensions.AddLength"
10263: dimension9 = profile3.Dimensions.AddLength(line5)
10264: stepName = "profile3.End"
10265: validation10 = profile3.[End](12)
10266: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10267: stepName = "profile3.Visible"
10268: profile3.Visible = False
10269: stepName = "helpers.BodyVolume"
10270: volume11 = BodyVolume(doc)
10271: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10272: array186 = TypedArray("Profile", New Object() {profile3})
10273: model = doc.Models.AddFiniteExtrudedProtrusion(1, array186, PlaneSide(plane1, 2, 2), 0.01)
10274: stepName = "helpers.CheckFeature"
10275: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10276: stepName = "model.ExtrudedProtrusions.Item"
10277: feature12 = model.ExtrudedProtrusions.Item(1)
10278: stepName = "helpers.EdgeAt"
10279: edge13 = EdgeAt(model, 0.01, 0.0, 0.01, 1)
10280: stepName = "helpers.BodyVolume"
10281: volume15 = BodyVolume(doc)
10282: stepName = "model.Chamfers.AddEqualSetback"
10283: array187 = TypedArray("Edge", New Object() {edge13})
10284: chamfer14 = model.Chamfers.AddEqualSetback(1, array187, 0.001)
10285: stepName = "helpers.CheckFeature"
10286: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
10287: stepName = "helpers.EdgeAt"
10288: edge16 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
10289: stepName = "helpers.BodyVolume"
10290: volume18 = BodyVolume(doc)
10291: stepName = "model.Rounds.Add"
10292: array188 = TypedArray("Edge", New Object() {edge16})
10293: array189 = TypedArray("Double", New Object() {0.002})
10294: round17 = model.Rounds.Add(1, array188, array189)
10295: stepName = "helpers.CheckFeature"
10296: CheckFeature(doc, round17, volume18, "change", "model.Rounds.Add", False)
            Case "X15b"
10298: stepName = "helpers.BasePlane"
10299: plane1 = BasePlane(doc, "XY")
10300: stepName = "doc.ProfileSets.Add"
10301: ps2 = doc.ProfileSets.Add()
10302: stepName = "ps2.Profiles.Add"
10303: profile3 = ps2.Profiles.Add(plane1)
10304: stepName = "profile3.Lines2d.AddBy2Points"
10305: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
10306: stepName = "profile3.Lines2d.AddBy2Points"
10307: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
10308: stepName = "profile3.Lines2d.AddBy2Points"
10309: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
10310: stepName = "profile3.Lines2d.AddBy2Points"
10311: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
10312: stepName = "profile3.Relations2d.AddKeypoint"
10313: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10314: stepName = "profile3.Relations2d.AddKeypoint"
10315: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10316: stepName = "profile3.Relations2d.AddKeypoint"
10317: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10318: stepName = "profile3.Relations2d.AddKeypoint"
10319: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10320: stepName = "profile3.Relations2d.AddFix"
10321: profile3.Relations2d.AddFix(line4)
10322: stepName = "profile3.Relations2d.AddFix"
10323: profile3.Relations2d.AddFix(line6)
10324: stepName = "profile3.Dimensions.Constraint"
10325: profile3.Dimensions.Constraint = False
10326: stepName = "profile3.Dimensions.AddLength"
10327: dimension8 = profile3.Dimensions.AddLength(line4)
10328: stepName = "profile3.Dimensions.AddLength"
10329: dimension9 = profile3.Dimensions.AddLength(line5)
10330: stepName = "profile3.End"
10331: validation10 = profile3.[End](12)
10332: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10333: stepName = "profile3.Visible"
10334: profile3.Visible = False
10335: stepName = "helpers.BodyVolume"
10336: volume11 = BodyVolume(doc)
10337: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10338: array190 = TypedArray("Profile", New Object() {profile3})
10339: model = doc.Models.AddFiniteExtrudedProtrusion(1, array190, PlaneSide(plane1, 2, 2), 0.01)
10340: stepName = "helpers.CheckFeature"
10341: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10342: stepName = "model.ExtrudedProtrusions.Item"
10343: feature12 = model.ExtrudedProtrusions.Item(1)
10344: stepName = "helpers.EdgeAt"
10345: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
10346: stepName = "helpers.BodyVolume"
10347: volume15 = BodyVolume(doc)
10348: stepName = "model.Rounds.Add"
10349: array191 = TypedArray("Edge", New Object() {edge13})
10350: array192 = TypedArray("Double", New Object() {0.002})
10351: round14 = model.Rounds.Add(1, array191, array192)
10352: stepName = "helpers.CheckFeature"
10353: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "E01a"
10355: stepName = "helpers.BasePlane"
10356: plane1 = BasePlane(doc, "XY")
10357: stepName = "doc.RefPlanes.AddParallelByDistance"
10358: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
10359: stepName = "helpers.BasePlane"
10360: plane3 = BasePlane(doc, "XY")
10361: stepName = "doc.RefPlanes.AddParallelByDistance"
10362: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
10363: stepName = "helpers.BasePlane"
10364: plane5 = BasePlane(doc, "XY")
10365: stepName = "doc.ProfileSets.Add"
10366: ps6 = doc.ProfileSets.Add()
10367: stepName = "ps6.Profiles.Add"
10368: profile7 = ps6.Profiles.Add(plane5)
10369: stepName = "profile7.Lines2d.AddBy2Points"
10370: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
10371: stepName = "profile7.Lines2d.AddBy2Points"
10372: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
10373: stepName = "profile7.Lines2d.AddBy2Points"
10374: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
10375: stepName = "profile7.Lines2d.AddBy2Points"
10376: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
10377: stepName = "profile7.Relations2d.AddKeypoint"
10378: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
10379: stepName = "profile7.Relations2d.AddKeypoint"
10380: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
10381: stepName = "profile7.Relations2d.AddKeypoint"
10382: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
10383: stepName = "profile7.Relations2d.AddKeypoint"
10384: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
10385: stepName = "profile7.Relations2d.AddFix"
10386: profile7.Relations2d.AddFix(line8)
10387: stepName = "profile7.Relations2d.AddFix"
10388: profile7.Relations2d.AddFix(line10)
10389: stepName = "profile7.Dimensions.Constraint"
10390: profile7.Dimensions.Constraint = False
10391: stepName = "profile7.Dimensions.AddLength"
10392: dimension12 = profile7.Dimensions.AddLength(line8)
10393: stepName = "profile7.Dimensions.AddLength"
10394: dimension13 = profile7.Dimensions.AddLength(line9)
10395: stepName = "profile7.End"
10396: validation14 = profile7.[End](12)
10397: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
10398: stepName = "profile7.Visible"
10399: profile7.Visible = False
10400: stepName = "helpers.BodyVolume"
10401: volume15 = BodyVolume(doc)
10402: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10403: array193 = TypedArray("Profile", New Object() {profile7})
10404: model = doc.Models.AddFiniteExtrudedProtrusion(1, array193, PlaneSide(plane5, 2, 2), 0.01)
10405: stepName = "helpers.CheckFeature"
10406: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10407: stepName = "model.ExtrudedProtrusions.Item"
10408: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01b"
10410: stepName = "helpers.BasePlane"
10411: plane1 = BasePlane(doc, "XY")
10412: stepName = "doc.RefPlanes.AddParallelByDistance"
10413: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
10414: stepName = "helpers.BasePlane"
10415: plane3 = BasePlane(doc, "XY")
10416: stepName = "doc.RefPlanes.AddParallelByDistance"
10417: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
10418: stepName = "helpers.BasePlane"
10419: plane5 = BasePlane(doc, "XY")
10420: stepName = "doc.ProfileSets.Add"
10421: ps6 = doc.ProfileSets.Add()
10422: stepName = "ps6.Profiles.Add"
10423: profile7 = ps6.Profiles.Add(plane5)
10424: stepName = "profile7.Lines2d.AddBy2Points"
10425: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
10426: stepName = "profile7.Lines2d.AddBy2Points"
10427: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
10428: stepName = "profile7.Lines2d.AddBy2Points"
10429: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
10430: stepName = "profile7.Lines2d.AddBy2Points"
10431: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
10432: stepName = "profile7.Relations2d.AddKeypoint"
10433: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
10434: stepName = "profile7.Relations2d.AddKeypoint"
10435: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
10436: stepName = "profile7.Relations2d.AddKeypoint"
10437: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
10438: stepName = "profile7.Relations2d.AddKeypoint"
10439: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
10440: stepName = "profile7.Relations2d.AddFix"
10441: profile7.Relations2d.AddFix(line8)
10442: stepName = "profile7.Relations2d.AddFix"
10443: profile7.Relations2d.AddFix(line10)
10444: stepName = "profile7.Dimensions.Constraint"
10445: profile7.Dimensions.Constraint = False
10446: stepName = "profile7.Dimensions.AddLength"
10447: dimension12 = profile7.Dimensions.AddLength(line8)
10448: stepName = "profile7.Dimensions.AddLength"
10449: dimension13 = profile7.Dimensions.AddLength(line9)
10450: stepName = "profile7.End"
10451: validation14 = profile7.[End](12)
10452: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
10453: stepName = "profile7.Visible"
10454: profile7.Visible = False
10455: stepName = "helpers.BodyVolume"
10456: volume15 = BodyVolume(doc)
10457: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10458: array194 = TypedArray("Profile", New Object() {profile7})
10459: model = doc.Models.AddFiniteExtrudedProtrusion(1, array194, PlaneSide(plane5, 2, 3), 0.01)
10460: stepName = "helpers.CheckFeature"
10461: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10462: stepName = "model.ExtrudedProtrusions.Item"
10463: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01c"
10465: stepName = "helpers.BasePlane"
10466: plane1 = BasePlane(doc, "XY")
10467: stepName = "doc.RefPlanes.AddParallelByDistance"
10468: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
10469: stepName = "helpers.BasePlane"
10470: plane3 = BasePlane(doc, "XY")
10471: stepName = "doc.RefPlanes.AddParallelByDistance"
10472: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
10473: stepName = "helpers.BasePlane"
10474: plane5 = BasePlane(doc, "XY")
10475: stepName = "doc.ProfileSets.Add"
10476: ps6 = doc.ProfileSets.Add()
10477: stepName = "ps6.Profiles.Add"
10478: profile7 = ps6.Profiles.Add(plane5)
10479: stepName = "profile7.Lines2d.AddBy2Points"
10480: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
10481: stepName = "profile7.Lines2d.AddBy2Points"
10482: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
10483: stepName = "profile7.Lines2d.AddBy2Points"
10484: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
10485: stepName = "profile7.Lines2d.AddBy2Points"
10486: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
10487: stepName = "profile7.Relations2d.AddKeypoint"
10488: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
10489: stepName = "profile7.Relations2d.AddKeypoint"
10490: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
10491: stepName = "profile7.Relations2d.AddKeypoint"
10492: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
10493: stepName = "profile7.Relations2d.AddKeypoint"
10494: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
10495: stepName = "profile7.Relations2d.AddFix"
10496: profile7.Relations2d.AddFix(line8)
10497: stepName = "profile7.Relations2d.AddFix"
10498: profile7.Relations2d.AddFix(line10)
10499: stepName = "profile7.Dimensions.Constraint"
10500: profile7.Dimensions.Constraint = False
10501: stepName = "profile7.Dimensions.AddLength"
10502: dimension12 = profile7.Dimensions.AddLength(line8)
10503: stepName = "profile7.Dimensions.AddLength"
10504: dimension13 = profile7.Dimensions.AddLength(line9)
10505: stepName = "profile7.End"
10506: validation14 = profile7.[End](12)
10507: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
10508: stepName = "profile7.Visible"
10509: profile7.Visible = False
10510: stepName = "helpers.BodyVolume"
10511: volume15 = BodyVolume(doc)
10512: stepName = "helpers.ExtrudeTwoSided"
10513: model = ExtrudeTwoSided(doc, profile7, 0.01, 0.004)
10514: stepName = "helpers.CheckFeature"
10515: CheckFeature(doc, model, volume15, "add", "two-sided extrusion", True)
10516: stepName = "model.ExtrudedProtrusions.Item"
10517: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01d"
10519: stepName = "helpers.BasePlane"
10520: plane1 = BasePlane(doc, "XY")
10521: stepName = "doc.RefPlanes.AddParallelByDistance"
10522: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
10523: stepName = "helpers.BasePlane"
10524: plane3 = BasePlane(doc, "XY")
10525: stepName = "doc.RefPlanes.AddParallelByDistance"
10526: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
10527: stepName = "helpers.BasePlane"
10528: plane5 = BasePlane(doc, "XY")
10529: stepName = "doc.ProfileSets.Add"
10530: ps6 = doc.ProfileSets.Add()
10531: stepName = "ps6.Profiles.Add"
10532: profile7 = ps6.Profiles.Add(plane5)
10533: stepName = "profile7.Lines2d.AddBy2Points"
10534: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
10535: stepName = "profile7.Lines2d.AddBy2Points"
10536: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
10537: stepName = "profile7.Lines2d.AddBy2Points"
10538: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
10539: stepName = "profile7.Lines2d.AddBy2Points"
10540: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
10541: stepName = "profile7.Relations2d.AddKeypoint"
10542: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
10543: stepName = "profile7.Relations2d.AddKeypoint"
10544: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
10545: stepName = "profile7.Relations2d.AddKeypoint"
10546: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
10547: stepName = "profile7.Relations2d.AddKeypoint"
10548: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
10549: stepName = "profile7.Relations2d.AddFix"
10550: profile7.Relations2d.AddFix(line8)
10551: stepName = "profile7.Relations2d.AddFix"
10552: profile7.Relations2d.AddFix(line10)
10553: stepName = "profile7.Dimensions.Constraint"
10554: profile7.Dimensions.Constraint = False
10555: stepName = "profile7.Dimensions.AddLength"
10556: dimension12 = profile7.Dimensions.AddLength(line8)
10557: stepName = "profile7.Dimensions.AddLength"
10558: dimension13 = profile7.Dimensions.AddLength(line9)
10559: stepName = "profile7.End"
10560: validation14 = profile7.[End](12)
10561: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
10562: stepName = "profile7.Visible"
10563: profile7.Visible = False
10564: stepName = "helpers.BasePlane"
10565: plane15 = BasePlane(doc, "XY")
10566: stepName = "doc.RefPlanes.AddParallelByDistance"
10567: plane16 = doc.RefPlanes.AddParallelByDistance(plane15, 0.012, PlaneSide(plane15, 2, 2))
10568: stepName = "helpers.BodyVolume"
10569: volume17 = BodyVolume(doc)
10570: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10571: array195 = TypedArray("Profile", New Object() {profile7})
10572: model = doc.Models.AddFiniteExtrudedProtrusion(1, array195, PlaneSide(plane5, 2, 2), 0.01, System.Reflection.Missing.Value, System.Reflection.Missing.Value, plane5, plane16)
10573: stepName = "helpers.CheckFeature"
10574: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10575: stepName = "model.ExtrudedProtrusions.Item"
10576: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "E01e"
10578: stepName = "helpers.BasePlane"
10579: plane1 = BasePlane(doc, "XY")
10580: stepName = "doc.RefPlanes.AddParallelByDistance"
10581: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
10582: stepName = "helpers.BasePlane"
10583: plane3 = BasePlane(doc, "XY")
10584: stepName = "doc.RefPlanes.AddParallelByDistance"
10585: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
10586: stepName = "helpers.BasePlane"
10587: plane5 = BasePlane(doc, "XY")
10588: stepName = "doc.ProfileSets.Add"
10589: ps6 = doc.ProfileSets.Add()
10590: stepName = "ps6.Profiles.Add"
10591: profile7 = ps6.Profiles.Add(plane5)
10592: stepName = "profile7.Lines2d.AddBy2Points"
10593: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
10594: stepName = "profile7.Lines2d.AddBy2Points"
10595: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
10596: stepName = "profile7.Lines2d.AddBy2Points"
10597: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
10598: stepName = "profile7.Lines2d.AddBy2Points"
10599: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
10600: stepName = "profile7.Relations2d.AddKeypoint"
10601: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
10602: stepName = "profile7.Relations2d.AddKeypoint"
10603: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
10604: stepName = "profile7.Relations2d.AddKeypoint"
10605: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
10606: stepName = "profile7.Relations2d.AddKeypoint"
10607: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
10608: stepName = "profile7.Relations2d.AddFix"
10609: profile7.Relations2d.AddFix(line8)
10610: stepName = "profile7.Relations2d.AddFix"
10611: profile7.Relations2d.AddFix(line10)
10612: stepName = "profile7.Dimensions.Constraint"
10613: profile7.Dimensions.Constraint = False
10614: stepName = "profile7.Dimensions.AddLength"
10615: dimension12 = profile7.Dimensions.AddLength(line8)
10616: stepName = "profile7.Dimensions.AddLength"
10617: dimension13 = profile7.Dimensions.AddLength(line9)
10618: stepName = "profile7.End"
10619: validation14 = profile7.[End](12)
10620: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
10621: stepName = "profile7.Visible"
10622: profile7.Visible = False
10623: stepName = "helpers.BasePlane"
10624: plane15 = BasePlane(doc, "XY")
10625: stepName = "doc.RefPlanes.AddParallelByDistance"
10626: plane16 = doc.RefPlanes.AddParallelByDistance(plane15, 0.012, PlaneSide(plane15, 2, 2))
10627: stepName = "helpers.BasePlane"
10628: plane17 = BasePlane(doc, "XY")
10629: stepName = "doc.RefPlanes.AddParallelByDistance"
10630: plane18 = doc.RefPlanes.AddParallelByDistance(plane17, 0.003, PlaneSide(plane17, 2, 1))
10631: stepName = "helpers.BodyVolume"
10632: volume19 = BodyVolume(doc)
10633: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10634: array196 = TypedArray("Profile", New Object() {profile7})
10635: model = doc.Models.AddFiniteExtrudedProtrusion(1, array196, PlaneSide(plane5, 2, 2), 0.01, System.Reflection.Missing.Value, System.Reflection.Missing.Value, plane18, plane16)
10636: stepName = "helpers.CheckFeature"
10637: CheckFeature(doc, model, volume19, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10638: stepName = "model.ExtrudedProtrusions.Item"
10639: feature20 = model.ExtrudedProtrusions.Item(1)
            Case "E01f"
10641: stepName = "helpers.BasePlane"
10642: plane1 = BasePlane(doc, "XY")
10643: stepName = "doc.RefPlanes.AddParallelByDistance"
10644: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
10645: stepName = "helpers.BasePlane"
10646: plane3 = BasePlane(doc, "XY")
10647: stepName = "doc.RefPlanes.AddParallelByDistance"
10648: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
10649: stepName = "helpers.BasePlane"
10650: plane5 = BasePlane(doc, "XY")
10651: stepName = "doc.ProfileSets.Add"
10652: ps6 = doc.ProfileSets.Add()
10653: stepName = "ps6.Profiles.Add"
10654: profile7 = ps6.Profiles.Add(plane5)
10655: stepName = "profile7.Lines2d.AddBy2Points"
10656: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
10657: stepName = "profile7.Lines2d.AddBy2Points"
10658: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
10659: stepName = "profile7.Lines2d.AddBy2Points"
10660: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
10661: stepName = "profile7.Lines2d.AddBy2Points"
10662: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
10663: stepName = "profile7.Relations2d.AddKeypoint"
10664: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
10665: stepName = "profile7.Relations2d.AddKeypoint"
10666: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
10667: stepName = "profile7.Relations2d.AddKeypoint"
10668: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
10669: stepName = "profile7.Relations2d.AddKeypoint"
10670: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
10671: stepName = "profile7.Relations2d.AddFix"
10672: profile7.Relations2d.AddFix(line8)
10673: stepName = "profile7.Relations2d.AddFix"
10674: profile7.Relations2d.AddFix(line10)
10675: stepName = "profile7.Dimensions.Constraint"
10676: profile7.Dimensions.Constraint = False
10677: stepName = "profile7.Dimensions.AddLength"
10678: dimension12 = profile7.Dimensions.AddLength(line8)
10679: stepName = "profile7.Dimensions.AddLength"
10680: dimension13 = profile7.Dimensions.AddLength(line9)
10681: stepName = "profile7.End"
10682: validation14 = profile7.[End](12)
10683: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
10684: stepName = "profile7.Visible"
10685: profile7.Visible = False
10686: stepName = "helpers.BodyVolume"
10687: volume15 = BodyVolume(doc)
10688: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10689: array197 = TypedArray("Profile", New Object() {profile7})
10690: model = doc.Models.AddFiniteExtrudedProtrusion(1, array197, PlaneSide(plane5, 2, 2), 0.01)
10691: stepName = "helpers.CheckFeature"
10692: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10693: stepName = "model.ExtrudedProtrusions.Item"
10694: feature16 = model.ExtrudedProtrusions.Item(1)
10695: stepName = "helpers.BodyVolume"
10696: volume17 = BodyVolume(doc)
10697: stepName = "helpers.TaperExtrusion"
10698: TaperExtrusion(doc, feature16, 0.08726646259971647, True)
10699: stepName = "helpers.CheckFeature"
10700: CheckFeature(doc, model, volume17, "change", "taper", True)
            Case "E02a"
10702: stepName = "helpers.BasePlane"
10703: plane1 = BasePlane(doc, "XY")
10704: stepName = "doc.ProfileSets.Add"
10705: ps2 = doc.ProfileSets.Add()
10706: stepName = "ps2.Profiles.Add"
10707: profile3 = ps2.Profiles.Add(plane1)
10708: stepName = "profile3.Lines2d.AddBy2Points"
10709: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
10710: stepName = "profile3.Lines2d.AddBy2Points"
10711: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
10712: stepName = "profile3.Lines2d.AddBy2Points"
10713: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
10714: stepName = "profile3.Lines2d.AddBy2Points"
10715: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
10716: stepName = "profile3.Relations2d.AddKeypoint"
10717: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10718: stepName = "profile3.Relations2d.AddKeypoint"
10719: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10720: stepName = "profile3.Relations2d.AddKeypoint"
10721: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10722: stepName = "profile3.Relations2d.AddKeypoint"
10723: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10724: stepName = "profile3.Relations2d.AddFix"
10725: profile3.Relations2d.AddFix(line4)
10726: stepName = "profile3.Relations2d.AddFix"
10727: profile3.Relations2d.AddFix(line6)
10728: stepName = "profile3.Dimensions.Constraint"
10729: profile3.Dimensions.Constraint = False
10730: stepName = "profile3.Dimensions.AddLength"
10731: dimension8 = profile3.Dimensions.AddLength(line4)
10732: stepName = "profile3.Dimensions.AddLength"
10733: dimension9 = profile3.Dimensions.AddLength(line5)
10734: stepName = "profile3.End"
10735: validation10 = profile3.[End](12)
10736: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10737: stepName = "profile3.Visible"
10738: profile3.Visible = False
10739: stepName = "helpers.BodyVolume"
10740: volume11 = BodyVolume(doc)
10741: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10742: array198 = TypedArray("Profile", New Object() {profile3})
10743: model = doc.Models.AddFiniteExtrudedProtrusion(1, array198, PlaneSide(plane1, 2, 2), 0.01)
10744: stepName = "helpers.CheckFeature"
10745: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10746: stepName = "model.ExtrudedProtrusions.Item"
10747: feature12 = model.ExtrudedProtrusions.Item(1)
10748: stepName = "helpers.BasePlane"
10749: plane13 = BasePlane(doc, "XY")
10750: stepName = "doc.ProfileSets.Add"
10751: ps14 = doc.ProfileSets.Add()
10752: stepName = "ps14.Profiles.Add"
10753: profile15 = ps14.Profiles.Add(plane13)
10754: stepName = "profile15.Circles2d.AddByCenterRadius"
10755: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
10756: stepName = "profile15.Relations2d.AddFix"
10757: profile15.Relations2d.AddFix(circle16)
10758: stepName = "profile15.Dimensions.Constraint"
10759: profile15.Dimensions.Constraint = False
10760: stepName = "profile15.Dimensions.AddCircularDiameter"
10761: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
10762: stepName = "profile15.End"
10763: validation18 = profile15.[End](12)
10764: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
10765: stepName = "profile15.Visible"
10766: profile15.Visible = False
10767: stepName = "helpers.NewBody"
10768: NewBody(doc, "Body3")
10769: stepName = "helpers.BodyVolume"
10770: volume19 = BodyVolume(doc)
10771: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10772: array199 = TypedArray("Profile", New Object() {profile15})
10773: model = doc.Models.AddFiniteExtrudedProtrusion(1, array199, PlaneSide(plane13, 2, 2), 0.015)
10774: stepName = "helpers.CheckFeature"
10775: CheckFeature(doc, model, volume19, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
            Case "E02b"
10777: stepName = "helpers.BasePlane"
10778: plane1 = BasePlane(doc, "XY")
10779: stepName = "doc.ProfileSets.Add"
10780: ps2 = doc.ProfileSets.Add()
10781: stepName = "ps2.Profiles.Add"
10782: profile3 = ps2.Profiles.Add(plane1)
10783: stepName = "profile3.Lines2d.AddBy2Points"
10784: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
10785: stepName = "profile3.Lines2d.AddBy2Points"
10786: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
10787: stepName = "profile3.Lines2d.AddBy2Points"
10788: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
10789: stepName = "profile3.Lines2d.AddBy2Points"
10790: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
10791: stepName = "profile3.Relations2d.AddKeypoint"
10792: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10793: stepName = "profile3.Relations2d.AddKeypoint"
10794: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10795: stepName = "profile3.Relations2d.AddKeypoint"
10796: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10797: stepName = "profile3.Relations2d.AddKeypoint"
10798: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10799: stepName = "profile3.Relations2d.AddFix"
10800: profile3.Relations2d.AddFix(line4)
10801: stepName = "profile3.Relations2d.AddFix"
10802: profile3.Relations2d.AddFix(line6)
10803: stepName = "profile3.Dimensions.Constraint"
10804: profile3.Dimensions.Constraint = False
10805: stepName = "profile3.Dimensions.AddLength"
10806: dimension8 = profile3.Dimensions.AddLength(line4)
10807: stepName = "profile3.Dimensions.AddLength"
10808: dimension9 = profile3.Dimensions.AddLength(line5)
10809: stepName = "profile3.End"
10810: validation10 = profile3.[End](12)
10811: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10812: stepName = "profile3.Visible"
10813: profile3.Visible = False
10814: stepName = "helpers.BodyVolume"
10815: volume11 = BodyVolume(doc)
10816: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10817: array200 = TypedArray("Profile", New Object() {profile3})
10818: model = doc.Models.AddFiniteExtrudedProtrusion(1, array200, PlaneSide(plane1, 2, 2), 0.01)
10819: stepName = "helpers.CheckFeature"
10820: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10821: stepName = "model.ExtrudedProtrusions.Item"
10822: feature12 = model.ExtrudedProtrusions.Item(1)
10823: stepName = "helpers.BasePlane"
10824: plane13 = BasePlane(doc, "XY")
10825: stepName = "doc.ProfileSets.Add"
10826: ps14 = doc.ProfileSets.Add()
10827: stepName = "ps14.Profiles.Add"
10828: profile15 = ps14.Profiles.Add(plane13)
10829: stepName = "profile15.Circles2d.AddByCenterRadius"
10830: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
10831: stepName = "profile15.Relations2d.AddFix"
10832: profile15.Relations2d.AddFix(circle16)
10833: stepName = "profile15.Dimensions.Constraint"
10834: profile15.Dimensions.Constraint = False
10835: stepName = "profile15.Dimensions.AddCircularDiameter"
10836: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
10837: stepName = "profile15.End"
10838: validation18 = profile15.[End](12)
10839: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
10840: stepName = "profile15.Visible"
10841: profile15.Visible = False
10842: stepName = "helpers.BodyVolume"
10843: volume20 = BodyVolume(doc)
10844: stepName = "model.ExtrudedProtrusions.AddFinite"
10845: feature19 = model.ExtrudedProtrusions.AddFinite(profile15, 1, PlaneSide(plane13, 2, 2), 0.015)
10846: stepName = "helpers.CheckFeature"
10847: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "E02c"
10849: stepName = "helpers.BasePlane"
10850: plane1 = BasePlane(doc, "XY")
10851: stepName = "doc.ProfileSets.Add"
10852: ps2 = doc.ProfileSets.Add()
10853: stepName = "ps2.Profiles.Add"
10854: profile3 = ps2.Profiles.Add(plane1)
10855: stepName = "profile3.Lines2d.AddBy2Points"
10856: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
10857: stepName = "profile3.Lines2d.AddBy2Points"
10858: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
10859: stepName = "profile3.Lines2d.AddBy2Points"
10860: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
10861: stepName = "profile3.Lines2d.AddBy2Points"
10862: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
10863: stepName = "profile3.Relations2d.AddKeypoint"
10864: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10865: stepName = "profile3.Relations2d.AddKeypoint"
10866: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10867: stepName = "profile3.Relations2d.AddKeypoint"
10868: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10869: stepName = "profile3.Relations2d.AddKeypoint"
10870: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10871: stepName = "profile3.Relations2d.AddFix"
10872: profile3.Relations2d.AddFix(line4)
10873: stepName = "profile3.Relations2d.AddFix"
10874: profile3.Relations2d.AddFix(line6)
10875: stepName = "profile3.Dimensions.Constraint"
10876: profile3.Dimensions.Constraint = False
10877: stepName = "profile3.Dimensions.AddLength"
10878: dimension8 = profile3.Dimensions.AddLength(line4)
10879: stepName = "profile3.Dimensions.AddLength"
10880: dimension9 = profile3.Dimensions.AddLength(line5)
10881: stepName = "profile3.End"
10882: validation10 = profile3.[End](12)
10883: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10884: stepName = "profile3.Visible"
10885: profile3.Visible = False
10886: stepName = "helpers.BodyVolume"
10887: volume11 = BodyVolume(doc)
10888: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10889: array201 = TypedArray("Profile", New Object() {profile3})
10890: model = doc.Models.AddFiniteExtrudedProtrusion(1, array201, PlaneSide(plane1, 2, 2), 0.01)
10891: stepName = "helpers.CheckFeature"
10892: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10893: stepName = "model.ExtrudedProtrusions.Item"
10894: feature12 = model.ExtrudedProtrusions.Item(1)
10895: stepName = "helpers.BasePlane"
10896: plane13 = BasePlane(doc, "XY")
10897: stepName = "doc.ProfileSets.Add"
10898: ps14 = doc.ProfileSets.Add()
10899: stepName = "ps14.Profiles.Add"
10900: profile15 = ps14.Profiles.Add(plane13)
10901: stepName = "profile15.Circles2d.AddByCenterRadius"
10902: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
10903: stepName = "profile15.Relations2d.AddFix"
10904: profile15.Relations2d.AddFix(circle16)
10905: stepName = "profile15.Dimensions.Constraint"
10906: profile15.Dimensions.Constraint = False
10907: stepName = "profile15.Dimensions.AddCircularDiameter"
10908: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
10909: stepName = "profile15.End"
10910: validation18 = profile15.[End](12)
10911: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
10912: stepName = "profile15.Visible"
10913: profile15.Visible = False
10914: stepName = "helpers.BodyVolume"
10915: volume20 = BodyVolume(doc)
10916: stepName = "model.ExtrudedCutouts.AddFinite"
10917: feature19 = model.ExtrudedCutouts.AddFinite(profile15, 1, PlaneSide(plane13, 2, 2), 0.015)
10918: stepName = "helpers.CheckFeature"
10919: CheckFeature(doc, feature19, volume20, "change", "model.ExtrudedCutouts.AddFinite", False)
            Case "E02d"
10921: stepName = "helpers.BasePlane"
10922: plane1 = BasePlane(doc, "XY")
10923: stepName = "doc.ProfileSets.Add"
10924: ps2 = doc.ProfileSets.Add()
10925: stepName = "ps2.Profiles.Add"
10926: profile3 = ps2.Profiles.Add(plane1)
10927: stepName = "profile3.Lines2d.AddBy2Points"
10928: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
10929: stepName = "profile3.Lines2d.AddBy2Points"
10930: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
10931: stepName = "profile3.Lines2d.AddBy2Points"
10932: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
10933: stepName = "profile3.Lines2d.AddBy2Points"
10934: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
10935: stepName = "profile3.Relations2d.AddKeypoint"
10936: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10937: stepName = "profile3.Relations2d.AddKeypoint"
10938: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10939: stepName = "profile3.Relations2d.AddKeypoint"
10940: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10941: stepName = "profile3.Relations2d.AddKeypoint"
10942: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10943: stepName = "profile3.Relations2d.AddFix"
10944: profile3.Relations2d.AddFix(line4)
10945: stepName = "profile3.Relations2d.AddFix"
10946: profile3.Relations2d.AddFix(line6)
10947: stepName = "profile3.Dimensions.Constraint"
10948: profile3.Dimensions.Constraint = False
10949: stepName = "profile3.Dimensions.AddLength"
10950: dimension8 = profile3.Dimensions.AddLength(line4)
10951: stepName = "profile3.Dimensions.AddLength"
10952: dimension9 = profile3.Dimensions.AddLength(line5)
10953: stepName = "profile3.End"
10954: validation10 = profile3.[End](12)
10955: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10956: stepName = "profile3.Visible"
10957: profile3.Visible = False
10958: stepName = "helpers.BodyVolume"
10959: volume11 = BodyVolume(doc)
10960: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10961: array202 = TypedArray("Profile", New Object() {profile3})
10962: model = doc.Models.AddFiniteExtrudedProtrusion(1, array202, PlaneSide(plane1, 2, 2), 0.01)
10963: stepName = "helpers.CheckFeature"
10964: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10965: stepName = "model.ExtrudedProtrusions.Item"
10966: feature12 = model.ExtrudedProtrusions.Item(1)
10967: stepName = "helpers.BasePlane"
10968: plane13 = BasePlane(doc, "XY")
10969: stepName = "doc.ProfileSets.Add"
10970: ps14 = doc.ProfileSets.Add()
10971: stepName = "ps14.Profiles.Add"
10972: profile15 = ps14.Profiles.Add(plane13)
10973: stepName = "profile15.Circles2d.AddByCenterRadius"
10974: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
10975: stepName = "profile15.Relations2d.AddFix"
10976: profile15.Relations2d.AddFix(circle16)
10977: stepName = "profile15.Dimensions.Constraint"
10978: profile15.Dimensions.Constraint = False
10979: stepName = "profile15.Dimensions.AddCircularDiameter"
10980: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
10981: stepName = "profile15.End"
10982: validation18 = profile15.[End](12)
10983: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
10984: stepName = "profile15.Visible"
10985: profile15.Visible = False
10986: stepName = "helpers.NewBody"
10987: NewBody(doc, "Body3")
10988: stepName = "helpers.BodyVolume"
10989: volume19 = BodyVolume(doc)
10990: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10991: array203 = TypedArray("Profile", New Object() {profile15})
10992: model = doc.Models.AddFiniteExtrudedProtrusion(1, array203, PlaneSide(plane13, 2, 2), 0.015)
10993: stepName = "helpers.CheckFeature"
10994: CheckFeature(doc, model, volume19, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10995: stepName = "helpers.BodyVolume"
10996: volume20 = BodyVolume(doc)
10997: stepName = "helpers.IntersectBodies"
10998: IntersectBodies(doc, 1, 2)
10999: stepName = "helpers.CheckFeature"
11000: CheckFeature(doc, model, volume20, "change", "intersect", True)
            Case "E02e"
11002: stepName = "helpers.BasePlane"
11003: plane1 = BasePlane(doc, "XY")
11004: stepName = "doc.ProfileSets.Add"
11005: ps2 = doc.ProfileSets.Add()
11006: stepName = "ps2.Profiles.Add"
11007: profile3 = ps2.Profiles.Add(plane1)
11008: stepName = "profile3.Lines2d.AddBy2Points"
11009: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11010: stepName = "profile3.Lines2d.AddBy2Points"
11011: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11012: stepName = "profile3.Lines2d.AddBy2Points"
11013: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11014: stepName = "profile3.Lines2d.AddBy2Points"
11015: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11016: stepName = "profile3.Relations2d.AddKeypoint"
11017: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11018: stepName = "profile3.Relations2d.AddKeypoint"
11019: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11020: stepName = "profile3.Relations2d.AddKeypoint"
11021: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11022: stepName = "profile3.Relations2d.AddKeypoint"
11023: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11024: stepName = "profile3.Relations2d.AddFix"
11025: profile3.Relations2d.AddFix(line4)
11026: stepName = "profile3.Relations2d.AddFix"
11027: profile3.Relations2d.AddFix(line6)
11028: stepName = "profile3.Dimensions.Constraint"
11029: profile3.Dimensions.Constraint = False
11030: stepName = "profile3.Dimensions.AddLength"
11031: dimension8 = profile3.Dimensions.AddLength(line4)
11032: stepName = "profile3.Dimensions.AddLength"
11033: dimension9 = profile3.Dimensions.AddLength(line5)
11034: stepName = "profile3.End"
11035: validation10 = profile3.[End](12)
11036: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11037: stepName = "profile3.Visible"
11038: profile3.Visible = False
11039: stepName = "helpers.BodyVolume"
11040: volume11 = BodyVolume(doc)
11041: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11042: array204 = TypedArray("Profile", New Object() {profile3})
11043: model = doc.Models.AddFiniteExtrudedProtrusion(1, array204, PlaneSide(plane1, 2, 2), 0.01)
11044: stepName = "helpers.CheckFeature"
11045: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11046: stepName = "model.ExtrudedProtrusions.Item"
11047: feature12 = model.ExtrudedProtrusions.Item(1)
11048: stepName = "helpers.BasePlane"
11049: plane13 = BasePlane(doc, "XY")
11050: stepName = "doc.ProfileSets.Add"
11051: ps14 = doc.ProfileSets.Add()
11052: stepName = "ps14.Profiles.Add"
11053: profile15 = ps14.Profiles.Add(plane13)
11054: stepName = "profile15.Circles2d.AddByCenterRadius"
11055: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
11056: stepName = "profile15.Relations2d.AddFix"
11057: profile15.Relations2d.AddFix(circle16)
11058: stepName = "profile15.Dimensions.Constraint"
11059: profile15.Dimensions.Constraint = False
11060: stepName = "profile15.Dimensions.AddCircularDiameter"
11061: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
11062: stepName = "profile15.End"
11063: validation18 = profile15.[End](12)
11064: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
11065: stepName = "profile15.Visible"
11066: profile15.Visible = False
11067: stepName = "helpers.BodyVolume"
11068: volume20 = BodyVolume(doc)
11069: stepName = "model.ExtrudedCutouts.AddThroughAll"
11070: feature19 = model.ExtrudedCutouts.AddThroughAll(profile15, 1, PlaneSide(plane13, 2, 2))
11071: stepName = "helpers.CheckFeature"
11072: CheckFeature(doc, feature19, volume20, "change", "model.ExtrudedCutouts.AddThroughAll", False)
            Case "E03a"
11074: stepName = "helpers.BasePlane"
11075: plane1 = BasePlane(doc, "XY")
11076: stepName = "doc.ProfileSets.Add"
11077: ps2 = doc.ProfileSets.Add()
11078: stepName = "ps2.Profiles.Add"
11079: profile3 = ps2.Profiles.Add(plane1)
11080: stepName = "profile3.Lines2d.AddBy2Points"
11081: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
11082: stepName = "profile3.Lines2d.AddBy2Points"
11083: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
11084: stepName = "profile3.Lines2d.AddBy2Points"
11085: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
11086: stepName = "profile3.Lines2d.AddBy2Points"
11087: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11088: stepName = "profile3.Relations2d.AddKeypoint"
11089: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11090: stepName = "profile3.Relations2d.AddKeypoint"
11091: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11092: stepName = "profile3.Relations2d.AddKeypoint"
11093: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11094: stepName = "profile3.Relations2d.AddKeypoint"
11095: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11096: stepName = "profile3.Relations2d.AddFix"
11097: profile3.Relations2d.AddFix(line4)
11098: stepName = "profile3.Relations2d.AddFix"
11099: profile3.Relations2d.AddFix(line6)
11100: stepName = "profile3.Dimensions.Constraint"
11101: profile3.Dimensions.Constraint = False
11102: stepName = "profile3.Dimensions.AddLength"
11103: dimension8 = profile3.Dimensions.AddLength(line4)
11104: stepName = "profile3.Dimensions.AddLength"
11105: dimension9 = profile3.Dimensions.AddLength(line5)
11106: stepName = "profile3.End"
11107: validation10 = profile3.[End](12)
11108: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11109: stepName = "profile3.Visible"
11110: profile3.Visible = False
11111: stepName = "helpers.BodyVolume"
11112: volume11 = BodyVolume(doc)
11113: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11114: array205 = TypedArray("Profile", New Object() {profile3})
11115: model = doc.Models.AddFiniteExtrudedProtrusion(1, array205, PlaneSide(plane1, 2, 2), 0.01)
11116: stepName = "helpers.CheckFeature"
11117: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11118: stepName = "model.ExtrudedProtrusions.Item"
11119: feature12 = model.ExtrudedProtrusions.Item(1)
11120: stepName = "helpers.BasePlane"
11121: plane13 = BasePlane(doc, "YZ")
11122: stepName = "doc.RefPlanes.AddParallelByDistance"
11123: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
11124: stepName = "helpers.BasePlane"
11125: plane15 = BasePlane(doc, "YZ")
11126: stepName = "doc.RefPlanes.AddParallelByDistance"
11127: plane16 = doc.RefPlanes.AddParallelByDistance(plane15, 0.03, PlaneSide(plane15, 0, 2))
11128: stepName = "helpers.SplitBody"
11129: SplitBody(doc, model, plane16)
            Case "E03b"
11131: stepName = "helpers.BasePlane"
11132: plane1 = BasePlane(doc, "XY")
11133: stepName = "doc.ProfileSets.Add"
11134: ps2 = doc.ProfileSets.Add()
11135: stepName = "ps2.Profiles.Add"
11136: profile3 = ps2.Profiles.Add(plane1)
11137: stepName = "profile3.Lines2d.AddBy2Points"
11138: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
11139: stepName = "profile3.Lines2d.AddBy2Points"
11140: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
11141: stepName = "profile3.Lines2d.AddBy2Points"
11142: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
11143: stepName = "profile3.Lines2d.AddBy2Points"
11144: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11145: stepName = "profile3.Relations2d.AddKeypoint"
11146: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11147: stepName = "profile3.Relations2d.AddKeypoint"
11148: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11149: stepName = "profile3.Relations2d.AddKeypoint"
11150: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11151: stepName = "profile3.Relations2d.AddKeypoint"
11152: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11153: stepName = "profile3.Relations2d.AddFix"
11154: profile3.Relations2d.AddFix(line4)
11155: stepName = "profile3.Relations2d.AddFix"
11156: profile3.Relations2d.AddFix(line6)
11157: stepName = "profile3.Dimensions.Constraint"
11158: profile3.Dimensions.Constraint = False
11159: stepName = "profile3.Dimensions.AddLength"
11160: dimension8 = profile3.Dimensions.AddLength(line4)
11161: stepName = "profile3.Dimensions.AddLength"
11162: dimension9 = profile3.Dimensions.AddLength(line5)
11163: stepName = "profile3.End"
11164: validation10 = profile3.[End](12)
11165: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11166: stepName = "profile3.Visible"
11167: profile3.Visible = False
11168: stepName = "helpers.BodyVolume"
11169: volume11 = BodyVolume(doc)
11170: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11171: array206 = TypedArray("Profile", New Object() {profile3})
11172: model = doc.Models.AddFiniteExtrudedProtrusion(1, array206, PlaneSide(plane1, 2, 2), 0.01)
11173: stepName = "helpers.CheckFeature"
11174: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11175: stepName = "model.ExtrudedProtrusions.Item"
11176: feature12 = model.ExtrudedProtrusions.Item(1)
11177: stepName = "helpers.BasePlane"
11178: plane13 = BasePlane(doc, "YZ")
11179: stepName = "doc.RefPlanes.AddParallelByDistance"
11180: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
11181: stepName = "helpers.BodyVolume"
11182: volume15 = BodyVolume(doc)
11183: stepName = "helpers.BasePlane"
11184: plane16 = BasePlane(doc, "YZ")
11185: stepName = "doc.RefPlanes.AddParallelByDistance"
11186: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 0, 2))
11187: stepName = "helpers.TrimBody"
11188: TrimBody(model, plane17, 5)
11189: stepName = "helpers.CheckFeature"
11190: CheckFeature(doc, model, volume15, "change", "trim", True)
            Case "E03c"
11192: stepName = "helpers.BasePlane"
11193: plane1 = BasePlane(doc, "XY")
11194: stepName = "doc.ProfileSets.Add"
11195: ps2 = doc.ProfileSets.Add()
11196: stepName = "ps2.Profiles.Add"
11197: profile3 = ps2.Profiles.Add(plane1)
11198: stepName = "profile3.Lines2d.AddBy2Points"
11199: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
11200: stepName = "profile3.Lines2d.AddBy2Points"
11201: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
11202: stepName = "profile3.Lines2d.AddBy2Points"
11203: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
11204: stepName = "profile3.Lines2d.AddBy2Points"
11205: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11206: stepName = "profile3.Relations2d.AddKeypoint"
11207: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11208: stepName = "profile3.Relations2d.AddKeypoint"
11209: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11210: stepName = "profile3.Relations2d.AddKeypoint"
11211: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11212: stepName = "profile3.Relations2d.AddKeypoint"
11213: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11214: stepName = "profile3.Relations2d.AddFix"
11215: profile3.Relations2d.AddFix(line4)
11216: stepName = "profile3.Relations2d.AddFix"
11217: profile3.Relations2d.AddFix(line6)
11218: stepName = "profile3.Dimensions.Constraint"
11219: profile3.Dimensions.Constraint = False
11220: stepName = "profile3.Dimensions.AddLength"
11221: dimension8 = profile3.Dimensions.AddLength(line4)
11222: stepName = "profile3.Dimensions.AddLength"
11223: dimension9 = profile3.Dimensions.AddLength(line5)
11224: stepName = "profile3.End"
11225: validation10 = profile3.[End](12)
11226: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11227: stepName = "profile3.Visible"
11228: profile3.Visible = False
11229: stepName = "helpers.BodyVolume"
11230: volume11 = BodyVolume(doc)
11231: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11232: array207 = TypedArray("Profile", New Object() {profile3})
11233: model = doc.Models.AddFiniteExtrudedProtrusion(1, array207, PlaneSide(plane1, 2, 2), 0.01)
11234: stepName = "helpers.CheckFeature"
11235: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11236: stepName = "model.ExtrudedProtrusions.Item"
11237: feature12 = model.ExtrudedProtrusions.Item(1)
11238: stepName = "helpers.BasePlane"
11239: plane13 = BasePlane(doc, "YZ")
11240: stepName = "doc.RefPlanes.AddParallelByDistance"
11241: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
11242: stepName = "helpers.BodyVolume"
11243: volume15 = BodyVolume(doc)
11244: stepName = "helpers.BasePlane"
11245: plane16 = BasePlane(doc, "YZ")
11246: stepName = "doc.RefPlanes.AddParallelByDistance"
11247: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 0, 2))
11248: stepName = "helpers.TrimBody"
11249: TrimBody(model, plane17, 4)
11250: stepName = "helpers.CheckFeature"
11251: CheckFeature(doc, model, volume15, "change", "trim", True)
            Case "E03d"
11253: stepName = "helpers.BasePlane"
11254: plane1 = BasePlane(doc, "XY")
11255: stepName = "doc.ProfileSets.Add"
11256: ps2 = doc.ProfileSets.Add()
11257: stepName = "ps2.Profiles.Add"
11258: profile3 = ps2.Profiles.Add(plane1)
11259: stepName = "profile3.Lines2d.AddBy2Points"
11260: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
11261: stepName = "profile3.Lines2d.AddBy2Points"
11262: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
11263: stepName = "profile3.Lines2d.AddBy2Points"
11264: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
11265: stepName = "profile3.Lines2d.AddBy2Points"
11266: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11267: stepName = "profile3.Relations2d.AddKeypoint"
11268: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11269: stepName = "profile3.Relations2d.AddKeypoint"
11270: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11271: stepName = "profile3.Relations2d.AddKeypoint"
11272: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11273: stepName = "profile3.Relations2d.AddKeypoint"
11274: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11275: stepName = "profile3.Relations2d.AddFix"
11276: profile3.Relations2d.AddFix(line4)
11277: stepName = "profile3.Relations2d.AddFix"
11278: profile3.Relations2d.AddFix(line6)
11279: stepName = "profile3.Dimensions.Constraint"
11280: profile3.Dimensions.Constraint = False
11281: stepName = "profile3.Dimensions.AddLength"
11282: dimension8 = profile3.Dimensions.AddLength(line4)
11283: stepName = "profile3.Dimensions.AddLength"
11284: dimension9 = profile3.Dimensions.AddLength(line5)
11285: stepName = "profile3.End"
11286: validation10 = profile3.[End](12)
11287: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11288: stepName = "profile3.Visible"
11289: profile3.Visible = False
11290: stepName = "helpers.BodyVolume"
11291: volume11 = BodyVolume(doc)
11292: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11293: array208 = TypedArray("Profile", New Object() {profile3})
11294: model = doc.Models.AddFiniteExtrudedProtrusion(1, array208, PlaneSide(plane1, 2, 2), 0.01)
11295: stepName = "helpers.CheckFeature"
11296: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11297: stepName = "model.ExtrudedProtrusions.Item"
11298: feature12 = model.ExtrudedProtrusions.Item(1)
11299: stepName = "helpers.BasePlane"
11300: plane13 = BasePlane(doc, "YZ")
11301: stepName = "doc.RefPlanes.AddParallelByDistance"
11302: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
11303: stepName = "helpers.FaceAt"
11304: face15 = FaceAt(model, 0.05, 0.03, 0.01, 0, 0, 1)
11305: stepName = "helpers.BasePlane"
11306: plane16 = BasePlane(doc, "YZ")
11307: stepName = "doc.RefPlanes.AddParallelByDistance"
11308: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 0, 2))
11309: stepName = "helpers.SplitFaceBy"
11310: SplitFaceBy(model, face15, plane17)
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
11324: stepName = "helpers.BasePlane"
11325: plane1 = BasePlane(doc, "XZ")
11326: stepName = "doc.ProfileSets.Add"
11327: ps2 = doc.ProfileSets.Add()
11328: stepName = "ps2.Profiles.Add"
11329: profile3 = ps2.Profiles.Add(plane1)
11330: stepName = "profile3.Lines2d.AddBy2Points"
11331: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.0, 0.0, 0), Coordinate(profile3, 0.04, 0.0, 0.0, 1))
11332: stepName = "profile3.Dimensions.Constraint"
11333: profile3.Dimensions.Constraint = False
11334: stepName = "profile3.Dimensions.AddLength"
11335: dimension5 = profile3.Dimensions.AddLength(line4)
11336: stepName = "profile3.Lines2d.AddBy2Points"
11337: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.0, 0.0, 0), Coordinate(profile3, 0.04, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.0, 0.005, 0), Coordinate(profile3, 0.04, 0.0, 0.005, 1))
11338: stepName = "profile3.Dimensions.Constraint"
11339: profile3.Dimensions.Constraint = False
11340: stepName = "profile3.Dimensions.AddLength"
11341: dimension7 = profile3.Dimensions.AddLength(line6)
11342: stepName = "profile3.Lines2d.AddBy2Points"
11343: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.0, 0.005, 0), Coordinate(profile3, 0.04, 0.0, 0.005, 1), Coordinate(profile3, 0.005, 0.0, 0.005, 0), Coordinate(profile3, 0.005, 0.0, 0.005, 1))
11344: stepName = "profile3.Dimensions.Constraint"
11345: profile3.Dimensions.Constraint = False
11346: stepName = "profile3.Dimensions.AddLength"
11347: dimension9 = profile3.Dimensions.AddLength(line8)
11348: stepName = "profile3.Lines2d.AddBy2Points"
11349: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.0, 0.005, 0), Coordinate(profile3, 0.005, 0.0, 0.005, 1), Coordinate(profile3, 0.005, 0.0, 0.03, 0), Coordinate(profile3, 0.005, 0.0, 0.03, 1))
11350: stepName = "profile3.Dimensions.Constraint"
11351: profile3.Dimensions.Constraint = False
11352: stepName = "profile3.Dimensions.AddLength"
11353: dimension11 = profile3.Dimensions.AddLength(line10)
11354: stepName = "profile3.Lines2d.AddBy2Points"
11355: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.0, 0.03, 0), Coordinate(profile3, 0.005, 0.0, 0.03, 1), Coordinate(profile3, 0.0, 0.0, 0.03, 0), Coordinate(profile3, 0.0, 0.0, 0.03, 1))
11356: stepName = "profile3.Dimensions.Constraint"
11357: profile3.Dimensions.Constraint = False
11358: stepName = "profile3.Dimensions.AddLength"
11359: dimension13 = profile3.Dimensions.AddLength(line12)
11360: stepName = "profile3.Lines2d.AddBy2Points"
11361: line14 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.03, 0), Coordinate(profile3, 0.0, 0.0, 0.03, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11362: stepName = "profile3.Dimensions.Constraint"
11363: profile3.Dimensions.Constraint = False
11364: stepName = "profile3.Dimensions.AddLength"
11365: dimension15 = profile3.Dimensions.AddLength(line14)
11366: stepName = "profile3.Relations2d.AddKeypoint"
11367: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
11368: stepName = "profile3.Relations2d.AddKeypoint"
11369: profile3.Relations2d.AddKeypoint(line6, 1, line8, 0)
11370: stepName = "profile3.Relations2d.AddKeypoint"
11371: profile3.Relations2d.AddKeypoint(line8, 1, line10, 0)
11372: stepName = "profile3.Relations2d.AddKeypoint"
11373: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
11374: stepName = "profile3.Relations2d.AddKeypoint"
11375: profile3.Relations2d.AddKeypoint(line12, 1, line14, 0)
11376: stepName = "profile3.Relations2d.AddFix"
11377: profile3.Relations2d.AddFix(line4)
11378: stepName = "profile3.End"
11379: validation16 = profile3.[End](12)
11380: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
11381: stepName = "profile3.Visible"
11382: profile3.Visible = False
11383: stepName = "helpers.BodyVolume"
11384: volume17 = BodyVolume(doc)
11385: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11386: array209 = TypedArray("Profile", New Object() {profile3})
11387: model = doc.Models.AddFiniteExtrudedProtrusion(1, array209, PlaneSide(plane1, 1, 2), 0.03)
11388: stepName = "helpers.CheckFeature"
11389: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11390: stepName = "model.ExtrudedProtrusions.Item"
11391: feature18 = model.ExtrudedProtrusions.Item(1)
11392: stepName = "helpers.FaceAt"
11393: face19 = FaceAt(model, 0.025, 0.015, 0.005, 0, 0, 1)
11394: stepName = "doc.RefPlanes.AddParallelByDistance"
11395: plane20 = doc.RefPlanes.AddParallelByDistance(face19, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
11396: stepName = "doc.ProfileSets.Add"
11397: ps21 = doc.ProfileSets.Add()
11398: stepName = "ps21.Profiles.Add"
11399: profile22 = ps21.Profiles.Add(plane20)
11400: stepName = "profile22.Holes2d.Add"
11401: point23 = profile22.Holes2d.Add(Coordinate(profile22, 0.025, 0.015, 0.005, 0), Coordinate(profile22, 0.025, 0.015, 0.005, 1))
11402: stepName = "profile22.End"
11403: validation24 = profile22.[End](1)
11404: If CInt(validation24) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation24))
11405: stepName = "profile22.Visible"
11406: profile22.Visible = False
11407: stepName = "doc.HoleDataCollection.Add"
11408: holedata25 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
11409: stepName = "helpers.BodyVolume"
11410: volume27 = BodyVolume(doc)
11411: stepName = "model.Holes.AddThroughAll"
11412: hole26 = model.Holes.AddThroughAll(profile22, 1, holedata25)
11413: stepName = "helpers.CheckFeature"
11414: CheckFeature(doc, hole26, volume27, "change", "model.Holes.AddThroughAll", False)
            Case "D05a"
            Case "D06a"
11417: stepName = "helpers.BasePlane"
11418: plane1 = BasePlane(doc, "XY")
11419: stepName = "doc.ProfileSets.Add"
11420: ps2 = doc.ProfileSets.Add()
11421: stepName = "ps2.Profiles.Add"
11422: profile3 = ps2.Profiles.Add(plane1)
11423: stepName = "profile3.Lines2d.AddBy2Points"
11424: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
11425: stepName = "profile3.Dimensions.Constraint"
11426: profile3.Dimensions.Constraint = False
11427: stepName = "profile3.Dimensions.AddLength"
11428: dimension5 = profile3.Dimensions.AddLength(line4)
11429: stepName = "profile3.Lines2d.AddBy2Points"
11430: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.02, 0.0, 0), Coordinate(profile3, 0.06, 0.02, 0.0, 1))
11431: stepName = "profile3.Dimensions.Constraint"
11432: profile3.Dimensions.Constraint = False
11433: stepName = "profile3.Dimensions.AddLength"
11434: dimension7 = profile3.Dimensions.AddLength(line6)
11435: stepName = "profile3.Lines2d.AddBy2Points"
11436: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.02, 0.0, 0), Coordinate(profile3, 0.06, 0.02, 0.0, 1), Coordinate(profile3, 0.04, 0.04, 0.0, 0), Coordinate(profile3, 0.04, 0.04, 0.0, 1))
11437: stepName = "profile3.Dimensions.Constraint"
11438: profile3.Dimensions.Constraint = False
11439: stepName = "profile3.Dimensions.AddLength"
11440: dimension9 = profile3.Dimensions.AddLength(line8)
11441: stepName = "profile3.Lines2d.AddBy2Points"
11442: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.04, 0.0, 0), Coordinate(profile3, 0.04, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
11443: stepName = "profile3.Dimensions.Constraint"
11444: profile3.Dimensions.Constraint = False
11445: stepName = "profile3.Dimensions.AddLength"
11446: dimension11 = profile3.Dimensions.AddLength(line10)
11447: stepName = "profile3.Lines2d.AddBy2Points"
11448: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11449: stepName = "profile3.Dimensions.Constraint"
11450: profile3.Dimensions.Constraint = False
11451: stepName = "profile3.Dimensions.AddLength"
11452: dimension13 = profile3.Dimensions.AddLength(line12)
11453: stepName = "profile3.Relations2d.AddKeypoint"
11454: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
11455: stepName = "profile3.Relations2d.AddKeypoint"
11456: profile3.Relations2d.AddKeypoint(line6, 1, line8, 0)
11457: stepName = "profile3.Relations2d.AddKeypoint"
11458: profile3.Relations2d.AddKeypoint(line8, 1, line10, 0)
11459: stepName = "profile3.Relations2d.AddKeypoint"
11460: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
11461: stepName = "profile3.Relations2d.AddFix"
11462: profile3.Relations2d.AddFix(line4)
11463: stepName = "profile3.End"
11464: validation14 = profile3.[End](12)
11465: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
11466: stepName = "profile3.Visible"
11467: profile3.Visible = False
11468: stepName = "helpers.BodyVolume"
11469: volume15 = BodyVolume(doc)
11470: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11471: array210 = TypedArray("Profile", New Object() {profile3})
11472: model = doc.Models.AddFiniteExtrudedProtrusion(1, array210, PlaneSide(plane1, 2, 2), 0.01)
11473: stepName = "helpers.CheckFeature"
11474: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11475: stepName = "model.ExtrudedProtrusions.Item"
11476: feature16 = model.ExtrudedProtrusions.Item(1)
11477: stepName = "helpers.FaceAt"
11478: face17 = FaceAt(model, 0.02, 0.02, 0.01, 0, 0, 1)
11479: stepName = "doc.RefPlanes.AddParallelByDistance"
11480: plane18 = doc.RefPlanes.AddParallelByDistance(face17, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
11481: stepName = "doc.ProfileSets.Add"
11482: ps19 = doc.ProfileSets.Add()
11483: stepName = "ps19.Profiles.Add"
11484: profile20 = ps19.Profiles.Add(plane18)
11485: stepName = "profile20.Holes2d.Add"
11486: point21 = profile20.Holes2d.Add(Coordinate(profile20, 0.02, 0.02, 0.01, 0), Coordinate(profile20, 0.02, 0.02, 0.01, 1))
11487: stepName = "profile20.End"
11488: validation22 = profile20.[End](1)
11489: If CInt(validation22) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation22))
11490: stepName = "profile20.Visible"
11491: profile20.Visible = False
11492: stepName = "doc.HoleDataCollection.Add"
11493: holedata23 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.01, 0.0, 0.0, 0.0, 0.0, 0)
11494: stepName = "helpers.BodyVolume"
11495: volume25 = BodyVolume(doc)
11496: stepName = "model.Holes.AddThroughAll"
11497: hole24 = model.Holes.AddThroughAll(profile20, 1, holedata23)
11498: stepName = "helpers.CheckFeature"
11499: CheckFeature(doc, hole24, volume25, "change", "model.Holes.AddThroughAll", False)
            Case "D08a"
            Case "D08b"
            Case "D09a"
            Case "D09b"
            Case "F01a"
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
11545: array211 = TypedArray("Profile", New Object() {profile3})
11546: model = doc.Models.AddFiniteExtrudedProtrusion(1, array211, PlaneSide(plane1, 2, 2), 0.01)
11547: stepName = "helpers.CheckFeature"
11548: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11549: stepName = "model.ExtrudedProtrusions.Item"
11550: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F04a"
11552: stepName = "helpers.BasePlane"
11553: plane1 = BasePlane(doc, "XY")
11554: stepName = "doc.ProfileSets.Add"
11555: ps2 = doc.ProfileSets.Add()
11556: stepName = "ps2.Profiles.Add"
11557: profile3 = ps2.Profiles.Add(plane1)
11558: stepName = "profile3.Lines2d.AddBy2Points"
11559: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11560: stepName = "profile3.Lines2d.AddBy2Points"
11561: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11562: stepName = "profile3.Lines2d.AddBy2Points"
11563: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11564: stepName = "profile3.Lines2d.AddBy2Points"
11565: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11566: stepName = "profile3.Relations2d.AddKeypoint"
11567: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11568: stepName = "profile3.Relations2d.AddKeypoint"
11569: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11570: stepName = "profile3.Relations2d.AddKeypoint"
11571: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11572: stepName = "profile3.Relations2d.AddKeypoint"
11573: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11574: stepName = "profile3.Relations2d.AddFix"
11575: profile3.Relations2d.AddFix(line4)
11576: stepName = "profile3.Relations2d.AddFix"
11577: profile3.Relations2d.AddFix(line6)
11578: stepName = "profile3.Dimensions.Constraint"
11579: profile3.Dimensions.Constraint = False
11580: stepName = "profile3.Dimensions.AddLength"
11581: dimension8 = profile3.Dimensions.AddLength(line4)
11582: stepName = "profile3.Dimensions.AddLength"
11583: dimension9 = profile3.Dimensions.AddLength(line5)
11584: stepName = "profile3.End"
11585: validation10 = profile3.[End](12)
11586: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11587: stepName = "profile3.Visible"
11588: profile3.Visible = False
11589: stepName = "helpers.BodyVolume"
11590: volume11 = BodyVolume(doc)
11591: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11592: array212 = TypedArray("Profile", New Object() {profile3})
11593: model = doc.Models.AddFiniteExtrudedProtrusion(1, array212, PlaneSide(plane1, 2, 2), 0.01)
11594: stepName = "helpers.CheckFeature"
11595: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11596: stepName = "model.ExtrudedProtrusions.Item"
11597: feature12 = model.ExtrudedProtrusions.Item(1)
11598: stepName = "helpers.FaceAt"
11599: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
11600: stepName = "doc.RefPlanes.AddParallelByDistance"
11601: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
11602: stepName = "doc.ProfileSets.Add"
11603: ps15 = doc.ProfileSets.Add()
11604: stepName = "ps15.Profiles.Add"
11605: profile16 = ps15.Profiles.Add(plane14)
11606: stepName = "profile16.Holes2d.Add"
11607: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
11608: stepName = "profile16.End"
11609: validation18 = profile16.[End](1)
11610: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
11611: stepName = "profile16.Visible"
11612: profile16.Visible = False
11613: stepName = "doc.HoleDataCollection.Add"
11614: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
11615: stepName = "helpers.BodyVolume"
11616: volume21 = BodyVolume(doc)
11617: stepName = "model.Holes.AddThroughAll"
11618: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
11619: stepName = "helpers.CheckFeature"
11620: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "F10a-block"
11622: stepName = "helpers.BasePlane"
11623: plane1 = BasePlane(doc, "XY")
11624: stepName = "doc.ProfileSets.Add"
11625: ps2 = doc.ProfileSets.Add()
11626: stepName = "ps2.Profiles.Add"
11627: profile3 = ps2.Profiles.Add(plane1)
11628: stepName = "profile3.Lines2d.AddBy2Points"
11629: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11630: stepName = "profile3.Lines2d.AddBy2Points"
11631: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11632: stepName = "profile3.Lines2d.AddBy2Points"
11633: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11634: stepName = "profile3.Lines2d.AddBy2Points"
11635: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11636: stepName = "profile3.Relations2d.AddKeypoint"
11637: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11638: stepName = "profile3.Relations2d.AddKeypoint"
11639: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11640: stepName = "profile3.Relations2d.AddKeypoint"
11641: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11642: stepName = "profile3.Relations2d.AddKeypoint"
11643: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11644: stepName = "profile3.Relations2d.AddFix"
11645: profile3.Relations2d.AddFix(line4)
11646: stepName = "profile3.Relations2d.AddFix"
11647: profile3.Relations2d.AddFix(line6)
11648: stepName = "profile3.Dimensions.Constraint"
11649: profile3.Dimensions.Constraint = False
11650: stepName = "profile3.Dimensions.AddLength"
11651: dimension8 = profile3.Dimensions.AddLength(line4)
11652: stepName = "profile3.Dimensions.AddLength"
11653: dimension9 = profile3.Dimensions.AddLength(line5)
11654: stepName = "profile3.End"
11655: validation10 = profile3.[End](12)
11656: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11657: stepName = "profile3.Visible"
11658: profile3.Visible = False
11659: stepName = "helpers.BodyVolume"
11660: volume11 = BodyVolume(doc)
11661: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11662: array213 = TypedArray("Profile", New Object() {profile3})
11663: model = doc.Models.AddFiniteExtrudedProtrusion(1, array213, PlaneSide(plane1, 2, 2), 0.01)
11664: stepName = "helpers.CheckFeature"
11665: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11666: stepName = "model.ExtrudedProtrusions.Item"
11667: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10a-pin"
11669: stepName = "helpers.BasePlane"
11670: plane1 = BasePlane(doc, "XY")
11671: stepName = "doc.ProfileSets.Add"
11672: ps2 = doc.ProfileSets.Add()
11673: stepName = "ps2.Profiles.Add"
11674: profile3 = ps2.Profiles.Add(plane1)
11675: stepName = "profile3.Circles2d.AddByCenterRadius"
11676: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
11677: stepName = "profile3.Relations2d.AddFix"
11678: profile3.Relations2d.AddFix(circle4)
11679: stepName = "profile3.Dimensions.Constraint"
11680: profile3.Dimensions.Constraint = False
11681: stepName = "profile3.Dimensions.AddCircularDiameter"
11682: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
11683: stepName = "profile3.End"
11684: validation6 = profile3.[End](12)
11685: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
11686: stepName = "profile3.Visible"
11687: profile3.Visible = False
11688: stepName = "helpers.BodyVolume"
11689: volume7 = BodyVolume(doc)
11690: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11691: array214 = TypedArray("Profile", New Object() {profile3})
11692: model = doc.Models.AddFiniteExtrudedProtrusion(1, array214, PlaneSide(plane1, 2, 2), 0.02)
11693: stepName = "helpers.CheckFeature"
11694: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11695: stepName = "model.ExtrudedProtrusions.Item"
11696: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "D09a-D09-part"
11698: stepName = "helpers.BasePlane"
11699: plane1 = BasePlane(doc, "XY")
11700: stepName = "doc.ProfileSets.Add"
11701: ps2 = doc.ProfileSets.Add()
11702: stepName = "ps2.Profiles.Add"
11703: profile3 = ps2.Profiles.Add(plane1)
11704: stepName = "profile3.Lines2d.AddBy2Points"
11705: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11706: stepName = "profile3.Lines2d.AddBy2Points"
11707: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11708: stepName = "profile3.Lines2d.AddBy2Points"
11709: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11710: stepName = "profile3.Lines2d.AddBy2Points"
11711: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11712: stepName = "profile3.Relations2d.AddKeypoint"
11713: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11714: stepName = "profile3.Relations2d.AddKeypoint"
11715: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11716: stepName = "profile3.Relations2d.AddKeypoint"
11717: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11718: stepName = "profile3.Relations2d.AddKeypoint"
11719: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11720: stepName = "profile3.Relations2d.AddFix"
11721: profile3.Relations2d.AddFix(line4)
11722: stepName = "profile3.Relations2d.AddFix"
11723: profile3.Relations2d.AddFix(line6)
11724: stepName = "profile3.Dimensions.Constraint"
11725: profile3.Dimensions.Constraint = False
11726: stepName = "profile3.Dimensions.AddLength"
11727: dimension8 = profile3.Dimensions.AddLength(line4)
11728: stepName = "profile3.Dimensions.AddLength"
11729: dimension9 = profile3.Dimensions.AddLength(line5)
11730: stepName = "profile3.End"
11731: validation10 = profile3.[End](12)
11732: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11733: stepName = "profile3.Visible"
11734: profile3.Visible = False
11735: stepName = "helpers.BodyVolume"
11736: volume11 = BodyVolume(doc)
11737: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11738: array215 = TypedArray("Profile", New Object() {profile3})
11739: model = doc.Models.AddFiniteExtrudedProtrusion(1, array215, PlaneSide(plane1, 2, 2), 0.01)
11740: stepName = "helpers.CheckFeature"
11741: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11742: stepName = "model.ExtrudedProtrusions.Item"
11743: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "D09b-D09-part"
11745: stepName = "helpers.BasePlane"
11746: plane1 = BasePlane(doc, "XY")
11747: stepName = "doc.ProfileSets.Add"
11748: ps2 = doc.ProfileSets.Add()
11749: stepName = "ps2.Profiles.Add"
11750: profile3 = ps2.Profiles.Add(plane1)
11751: stepName = "profile3.Lines2d.AddBy2Points"
11752: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11753: stepName = "profile3.Lines2d.AddBy2Points"
11754: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11755: stepName = "profile3.Lines2d.AddBy2Points"
11756: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11757: stepName = "profile3.Lines2d.AddBy2Points"
11758: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11759: stepName = "profile3.Relations2d.AddKeypoint"
11760: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11761: stepName = "profile3.Relations2d.AddKeypoint"
11762: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11763: stepName = "profile3.Relations2d.AddKeypoint"
11764: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11765: stepName = "profile3.Relations2d.AddKeypoint"
11766: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11767: stepName = "profile3.Relations2d.AddFix"
11768: profile3.Relations2d.AddFix(line4)
11769: stepName = "profile3.Relations2d.AddFix"
11770: profile3.Relations2d.AddFix(line6)
11771: stepName = "profile3.Dimensions.Constraint"
11772: profile3.Dimensions.Constraint = False
11773: stepName = "profile3.Dimensions.AddLength"
11774: dimension8 = profile3.Dimensions.AddLength(line4)
11775: stepName = "profile3.Dimensions.AddLength"
11776: dimension9 = profile3.Dimensions.AddLength(line5)
11777: stepName = "profile3.End"
11778: validation10 = profile3.[End](12)
11779: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11780: stepName = "profile3.Visible"
11781: profile3.Visible = False
11782: stepName = "helpers.BodyVolume"
11783: volume11 = BodyVolume(doc)
11784: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11785: array216 = TypedArray("Profile", New Object() {profile3})
11786: model = doc.Models.AddFiniteExtrudedProtrusion(1, array216, PlaneSide(plane1, 2, 2), 0.01)
11787: stepName = "helpers.CheckFeature"
11788: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11789: stepName = "model.ExtrudedProtrusions.Item"
11790: feature12 = model.ExtrudedProtrusions.Item(1)
            Case Else
11792: Throw New Exception("No emitted design: " & id)
        End Select
        Catch ex As Exception
11795: If flangeDiagnosticText <> "" Then LogMessage(id & ": " & flangeDiagnosticText)
11796: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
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
11807: Return ConvertLibrary(DirectCast(library, System.Runtime.InteropServices.ComTypes.ITypeLib))
    End Function
    Public Shared Function ConvertLibrary(ByVal library As System.Runtime.InteropServices.ComTypes.ITypeLib) As System.Reflection.Assembly
11810: Dim name As String = System.Runtime.InteropServices.Marshal.GetTypeLibName(library)
11811: If Cache.ContainsKey(name) Then Return Cache(name)
11812: Dim converter As New System.Runtime.InteropServices.TypeLibConverter()
11813: Dim result As System.Reflection.Assembly = converter.ConvertTypeLibToAssembly(library, "Interop." & name & ".dll", System.Runtime.InteropServices.TypeLibImporterFlags.None, New InteropSink(), Nothing, Nothing, "Interop." & name, Nothing)
        Cache.Add(name, result)
11815: Return result
    End Function
End Class

'@
Add-Type -TypeDefinition $source -Language VisualBasic -ReferencedAssemblies 'System.dll','System.Core.dll','Microsoft.VisualBasic.dll','System.Web.Extensions.dll'
$designs = @'
[{"id":"P01a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P01b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":7200,"bbox":[[-10,-15,0],[10,15,12]]}},{"id":"P02a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":62831.85,"bbox":[[-30,-30,0],[30,30,40]]}},{"id":"P02b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":47123.89,"bbox":[[null,null,0],[null,null,40]],"hints":[{"bbox":[[null,null,-40],[null,null,0]],"text":"It sits below the XY plane (upside down). Fig. 2 shows how to keep it above."}]}},{"id":"P03a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5803.65,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P03b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5671.7,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P04a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5991.42,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P04b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5980.69,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P04c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5982.83,"bbox":[[-10,-15,0],[10,15,10]],"hints":[{"volume":5961.36,"text":"Both edges look like R3, so it was probably made from P04b. Open P04a (R2), add the second edge to the same fillet, and Save As P04c."}]}},{"id":"P04d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":null,"bbox":[[-10,-15,0],[10,15,10]],"manual":"How the radius changes between the two ends is up to the app, so we compare the volume by hand (about 5990.7 mm\u00b3 if the radius grows evenly from R1 at the bottom to R3 at the top)."}},{"id":"P04e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":null,"bbox":[[-10,-15,0],[10,15,10]],"manual":"By symmetry, the evenly varying fillet has the same volume as P04d (about 5990.7 mm\u00b3), so we compare the volume by hand."}},{"id":"P05a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5990,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P05b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5977.5,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P05c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5980,"bbox":[[-10,-15,0],[10,15,10]],"hints":[{"volume":5960,"text":"Both distances look like 2. Distance 1 is 1, Distance 2 is 2."}]}},{"id":"P05d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5980,"bbox":[[-10,-15,0],[10,15,10]],"manual":"Flip swaps the 1 and the 2 between the faces, so its numbers match your P05c on purpose; we check by hand that the 2 is on the other face. P05d must not be the same as P05c.","hints":[{"volume":5960,"text":"Both distances look like 2. Distance 1 is 1, Distance 2 is 2."}]}},{"id":"P05e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5976.91,"bbox":[[-10,-15,0],[10,15,10]],"hints":[{"volume":5930.72,"text":"The cut is 2 \u00d7 3.46, not 2 \u00d7 1.15: the angle looks like 60\u00b0, or it was measured from the other face. Check the Angle is 30; if it is, write on the card that the app measured it from the other face."},{"volume":5960,"text":"Both sides of the cut look like 2: the angle may still be 45\u00b0. Set the Angle to 30."}]}},{"id":"P05f","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5976.91,"bbox":[[-10,-15,0],[10,15,10]],"manual":"Flip moves the 2 to the other face, so its numbers match your P05e on purpose; we check by hand that the 2 runs along the other face. P05f must not be the same as P05e.","hints":[{"volume":5930.72,"text":"The cut is 2 \u00d7 3.46, not 2 \u00d7 1.15: the angle looks like 60\u00b0, or it was measured from the other face. Check the Angle is 30; if it is, write on the card that the app measured it from the other face."},{"volume":5960,"text":"Both sides of the cut look like 2: the angle may still be 45\u00b0. Set the Angle to 30."}]}},{"id":"P06a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":2098.5,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P06b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":2672,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P07a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":11623.01,"bbox":[[0,0,0],[60,40,5]]}},{"id":"P07b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":11497.35,"bbox":[[0,0,0],[60,40,5]]}},{"id":"P08a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":13288.94,"bbox":[[-30,-30,0],[30,30,5]]}},{"id":"P08b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":13006.19,"bbox":[[-30,-30,0],[30,30,5]]}},{"id":"P09a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6250,"bbox":[[-10,-20,0],[10,20,10]]}},{"id":"P09b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6300,"bbox":[[-10,-20,0],[10,20,10]]}},{"id":"P10a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":825.71}},{"id":"P10b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":1290.17}},{"id":"P11a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"bbox":[[-10,-10,0],[10,10,30]]}},{"id":"P11b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"bbox":[[-10,-10,0],[10,10,40]]}},{"id":"P12a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"size":[20,30,10]}},{"id":"P12b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":9375,"size":[25,30,12.5]}},{"id":"P13a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":392.7,"bbox":[[-5,-5,15],[5,5,20]]}},{"id":"P13b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":392.7,"bbox":[[-5,-5,20],[5,5,25]]}},{"id":"P14a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":299.43}},{"id":"P14b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":318.09}},{"id":"P15a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P15b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P16a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":392.7,"size":[5,5,20]}},{"id":"S01a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":12000,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S01b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2.5,"bend_radius":1,"k_factor":0.44},"volume":15000,"bbox":[[0,0,0],[100,60,2.5]]}},{"id":"S02a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32,"bbox":[[0,0,0],[100,null,20]]}},{"id":"S02b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":16428.32,"bbox":[[0,0,0],[100,null,25]]}},{"id":"S02c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"The volume depends on the option you picked; we compare it by hand."}},{"id":"S02d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"The volume depends on the option you picked; we compare it by hand."}},{"id":"S02e","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"The volume depends on the option you picked; we compare it by hand."}},{"id":"S02f","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[100,null,20]],"manual":"A part-width flange adds bend reliefs at its ends; we compare it by hand."}},{"id":"S02g","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[100,null,20]],"manual":"A part-width flange adds bend reliefs at its ends; we compare it by hand."}},{"id":"S02h","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32,"bbox":[[0,0,0],[100,null,20]],"manual":"The relief depth doesn't change this part's shape, so we check the setting in the file by hand."}},{"id":"S02i","scripted":false,"why_not":"Installed ordered Solid Edge 2026 has no bend-transition choice for a flange: probed on a real install (2026-11-22) the members of Flange (50), MultiEdgeFlange (59) and ContourFlange (64), the 26 arguments of MultiEdgeFlanges.Add and Flanges.Add, and the 26 sheet-metal rules of the document; none selects how the bends of a flange meet (the only member with Transition in its name on the sheet-metal document switches the solution manager), and a COM setter probe of a BendTransition member was rejected","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"We check the bend transition by hand."}},{"id":"S03a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03e","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03f","scripted":false,"why_not":"Probed 2026 CE full-width/default round bend relief with the specified circular corner relief leaves this twin identical to S03a (volume, faces, bounds and vertex fingerprint); cannot satisfy differs_from while preserving the requested defaults","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S04a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":16970.8}},{"id":"S04b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":17027.88}},{"id":"S04c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"A double hem has values the recipe leaves as they come; we check it by hand.","differs_from":"a"}},{"id":"S04d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"A teardrop hem has values the recipe leaves as they come; we check it by hand.","differs_from":"a"}},{"id":"S04e","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"A rolled hem has values the recipe leaves as they come; we check it by hand.","differs_from":"a"}},{"id":"S04f","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":16970.8,"manual":"Folding the hem the other way keeps the same size and volume, so we check the direction in the file by hand."}},{"id":"S04g","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"A longer hem has values the recipe leaves as they come; we check it by hand.","differs_from":"a"}},{"id":"S05a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}],"flat":[116.95,76.95]}},{"id":"S06a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32}},{"id":"S06b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32}},{"id":"S06c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32,"manual":"The relief width doesn't change this part's size or volume, so we check the setting in the file by hand."}},{"id":"S06d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32,"manual":"The relief shape doesn't change this part's size or volume, so we check the setting in the file by hand."}},{"id":"S07a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11996.14,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S07b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11989.27,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S07c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11984.55,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S13a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11943.45,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S13b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11830.35,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S13c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11660.71,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S13d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11660.71,"bbox":[[0,0,0],[100,60,2]],"flat":[100,60]}},{"id":"A01a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A01b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A01c","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A01d","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A01e","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A02a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A02b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A03a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A03b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A04a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A04b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A05a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A05b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A06a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A06b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A07a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A07b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A08a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A08b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A09a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A09b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A10a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A10b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"S08a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"manual":"The size depends on which side the thickness went; we compare it by hand."}},{"id":"S08b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"manual":"The size depends on which side the thickness went; we compare it by hand."}},{"id":"S09a","scripted":false,"why_not":"Contour flange on an existing edge: ContourFlanges.Add (22 arguments, the last is the chained edge set) was probed on Solid Edge 2026 (2026-11-23) with the open profile starting on the plate edge, every extent (to end of edge, finite), both projection sides, bend relief none/rectangular/fillet/rip and corner relief none/closed: with the edge as an Object[] the server raises a fault (RPC_E_SERVERFAULT), with a typed Edge[], the single edge or no edge the call returns E_FAIL; AddSync and AddSyncEx fault the same way, AddEx and Add3 need the key-point arguments and were not accepted, so no working call is confirmed; the base contour flange (Models.AddBaseContourFlange) is confirmed and used for S08","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"bbox":[[0,null,0],[100,null,null]],"manual":"The flange shape depends on the edge options; we compare it by hand."}},{"id":"S09b","scripted":false,"why_not":"Contour flange on an existing edge: ContourFlanges.Add (22 arguments, the last is the chained edge set) was probed on Solid Edge 2026 (2026-11-23) with the open profile starting on the plate edge, every extent (to end of edge, finite), both projection sides, bend relief none/rectangular/fillet/rip and corner relief none/closed: with the edge as an Object[] the server raises a fault (RPC_E_SERVERFAULT), with a typed Edge[], the single edge or no edge the call returns E_FAIL; AddSync and AddSyncEx fault the same way, AddEx and Add3 need the key-point arguments and were not accepted, so no working call is confirmed; the base contour flange (Models.AddBaseContourFlange) is confirmed and used for S08","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"bbox":[[0,null,0],[100,null,null]],"manual":"The flange shape depends on the edge options; we compare it by hand."}},{"id":"S10a","scripted":false,"why_not":"Probed on Solid Edge 2026: Bends.Add takes one bend-line profile sketched on a flat face, an angle, a fixed side, a moving side and a direction, and folds that one sheet about the line (a 100 x 60 plate with a line at y 30 folded 90 degrees gave bounds y 28.477 to 60, z 0 to 31.523); Tabs has only AddTab (one more flat face), and no member of Bends, Tabs, Flanges, ContourFlanges or Unbends takes two separate faces and joins them with a bend","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"bbox":[[0,0,0],[100,null,30]],"manual":"The bend depends on its options; we compare it by hand."}},{"id":"S11a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"volume":15390.62,"bbox":[[0,0,0],[100,76.95,2]]}},{"id":"S11b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"volume":15428.32,"bbox":[[0,0,0],[100,null,20]]}},{"id":"S12a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"volume":14780.78,"bbox":[[0,0,0],[100,null,20]]}},{"id":"S14a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{}},{"id":"S15a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{}},{"id":"S15b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{}},{"id":"X01a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":2000,"bbox":[[0,0,0],[50,10,5]]}},{"id":"X01b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":2000,"bbox":[[0,0,0],[50,10,5]]}},{"id":"X01c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":1000,"bbox":[[30,0,0],[50,10,5]]}},{"id":"X02a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5607.3,"bbox":[[-20,-15,0],[20,15,5]],"hints":[{"volume":6000,"text":"The block is solid: the extrude took the disc too. Take only the region between the circle and the rectangle."}]}},{"id":"X02b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":392.7,"bbox":[[-5,-5,0],[5,5,5]]}},{"id":"X02c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-20,-15,0],[20,15,5]]}},{"id":"X03a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":500,"bbox":[[20,10,0],[30,20,5]]}},{"id":"X03b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":3000,"bbox":[[0,0,0],[30,20,5]]}},{"id":"X03c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5500,"bbox":[[0,0,0],[50,30,5]]}},{"id":"X04a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6500,"bbox":[[-10,-15,0],[10,15,15]]}},{"id":"X04b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5700,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"X05a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[0,0,0],[50,20,10]]}},{"id":"X05b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":8000,"bbox":[[0,0,0],[50,20,15]]}},{"id":"X06a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":785.4,"bbox":[[-10,0,0],[10,10,5]]}},{"id":"X06b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":785.4,"bbox":[[-10,0,0],[10,10,5]]}},{"id":"X06c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":1392.7,"bbox":[[-15,-5,0],[15,5,5]]}},{"id":"X07a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"X07b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"X08a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5980.69,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"X08b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5946.35,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"X09a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"bbox":[[null,null,0],[null,null,5]]}},{"id":"X10a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10f","scripted":false,"why_not":"Measured on Solid Edge 2026 (z87): the helix protrusion call (Models.AddFiniteBaseHelix) with a zero height still builds a helix pitch x turns tall, so it makes no flat spiral; with a taper angle or taper by ratio it adds no solid at all; and HelicalCurves.AddSpiralCurve (the flat spiral curve, all three of its methods) fails with an invalid index because a new part has no reference axis to give it (RefAxes.Count is 0)","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10g","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X11a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X11b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X12a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X12b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X12c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X13a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X13b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X14a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X14b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X15a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X15b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"E01a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"E01b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,-5],[10,15,5]]}},{"id":"E01c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":8400,"bbox":[[-10,-15,-4],[10,15,10]]}},{"id":"E01d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":7200,"bbox":[[-10,-15,0],[10,15,12]]}},{"id":"E01e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":9000,"bbox":[[-10,-15,-3],[10,15,12]]}},{"id":"E01f","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5572.76,"bbox":[[-10,-15,0],[10,15,10]],"hints":[{"volume":6447.65,"text":"The taper went outward, so the block widens as it rises. Use \u22125\u00b0 (or flip the taper) so it narrows."}]}},{"id":"E02a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":9015.93,"bbox":[[-10,-15,0],[10,15,15]],"hints":[{"volume":7005.31,"text":"The cylinder joined the block. For a, the operation is New Solid, so it stays a second body."}]}},{"id":"E02b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":7005.31,"bbox":[[-10,-15,0],[10,15,15]]}},{"id":"E02c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":3989.38,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"E02d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":2010.62,"bbox":[[-8,-8,0],[8,8,10]]}},{"id":"E02e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":3989.38,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"E03a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":60000,"bbox":[[0,0,0],[100,60,10]],"hints":[{"volume":18000,"text":"Only the x 0\u202630 side is left. For a, the method is Split Solid, so both bodies stay."},{"volume":42000,"text":"Only the x 30\u2026100 side is left. For a, the method is Split Solid, so both bodies stay."}]}},{"id":"E03b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":18000,"bbox":[[0,0,0],[30,60,10]],"hints":[{"volume":42000,"text":"The wrong side was removed: b keeps x 0\u202630 and removes the +X side."}]}},{"id":"E03c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":42000,"bbox":[[30,0,0],[100,60,10]],"hints":[{"volume":18000,"text":"The wrong side was removed: c keeps x 30\u2026100 and removes the \u2212X side."}]}},{"id":"E03d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":60000,"bbox":[[0,0,0],[100,60,10]],"manual":"Splitting with a surface gives the same bodies as the work plane, so we check the method in the file by hand."}},{"id":"E03e","scripted":false,"why_not":"Built and measured on Solid Edge 2026 (z87): Splits.Add with the extruded surface as tool (its construction body) splits the block into the same two bodies as the plane tool of E03a (volume 60000, bounds 0 to 100, 12 faces, same vertices), so the recipe check that this twin must differ from E03a cannot pass","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":60000,"manual":"Splitting with a surface gives the same two solids as the work plane (the surface is removed afterwards), so it looks the same as E03a and we check the method in the file by hand."}},{"id":"D01a","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F01a","stem":"F01a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"F01a.par","parts":[{"id":"F01a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F01a","views":[{"type":"base","orientation":"Front","scale":"1:1"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D01b","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F01a","stem":"F01a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"F01a.par","parts":[{"id":"F01a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F01a","views":[{"type":"base","orientation":"Front","scale":"1:1"},{"type":"projected","orientation":"Top"},{"type":"projected","orientation":"Right"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D01c","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F01a","stem":"F01a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"F01a.par","parts":[{"id":"F01a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F01a","views":[{"type":"base","orientation":"Front","scale":"1:1"},{"type":"projected","orientation":"isometric"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D01d","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F01a","stem":"F01a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"F01a.par","parts":[{"id":"F01a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A3","orientation":"portrait_if_available","model":"F01a","views":[{"type":"base","orientation":"Front","scale":"1:1"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D01e","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F01a","stem":"F01a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"F01a.par","parts":[{"id":"F01a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F01a","views":[{"type":"base","orientation":"Front","scale":"1:1"},{"type":"detail","center":"base_top_right_corner","diameter":5,"scale":"2:1"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D01f","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F01a","stem":"F01a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"F01a.par","parts":[{"id":"F01a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F01a","views":[{"type":"base","orientation":"Front","scale":"1:1"}],"dimensions":[{"type":"linear","value":20,"axis":"width"},{"type":"linear","value":10,"axis":"height"}],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D01g","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F01a","stem":"F01a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"F01a.par","parts":[{"id":"F01a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F01a","views":[{"type":"base","orientation":"Front","scale":"1:1"}],"dimensions":[],"note":{"text":"TEST NOTE","leader":"base_top_edge"},"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D01h","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F01a","stem":"F01a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"F01a.par","parts":[{"id":"F01a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F01a","views":[{"type":"base","orientation":"Front","scale":"1:1"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":{"title":"D01H","part_number":"P-001","designer":"VOL"},"export":null,"edit":null,"update":false}},{"id":"D02a","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F01a","stem":"F01a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"F01a.par","parts":[{"id":"F01a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F01a","views":[{"type":"base","orientation":"Front","scale":"1:1"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]},{"number":2,"size":"A4","orientation":"landscape","model":"F01a","views":[{"type":"base","model":"F01a","orientation":"Top","scale":"1:1"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D03a","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F04a","stem":"F04a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"},{"type":"hole","at":[0,0,10],"on_face":{"face":{"contains":[0,0,10],"normal":"+Z"}},"hole_type":"simple","dia":5,"through_all":true}],"file":"F04a.par","parts":[{"id":"F04a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"},{"type":"hole","at":[0,0,10],"on_face":{"face":{"contains":[0,0,10],"normal":"+Z"}},"hole_type":"simple","dia":5,"through_all":true}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F04a","views":[{"type":"base","orientation":"Front","scale":"1:1"},{"type":"section","label":"A-A","line":{"x":0,"direction":"vertical"},"placement":"beside"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D03b","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F04a","stem":"F04a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"},{"type":"hole","at":[0,0,10],"on_face":{"face":{"contains":[0,0,10],"normal":"+Z"}},"hole_type":"simple","dia":5,"through_all":true}],"file":"F04a.par","parts":[{"id":"F04a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"},{"type":"hole","at":[0,0,10],"on_face":{"face":{"contains":[0,0,10],"normal":"+Z"}},"hole_type":"simple","dia":5,"through_all":true}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F04a","views":[{"type":"base","orientation":"Front","scale":"1:1"},{"type":"section","label":"A-A","line":{"x":0,"direction":"vertical"},"placement":"beside"}],"dimensions":[{"view":"A-A","type":"linear","value":5,"across":"hole"}],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D03c","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F04a","stem":"F04a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"},{"type":"hole","at":[0,0,10],"on_face":{"face":{"contains":[0,0,10],"normal":"+Z"}},"hole_type":"simple","dia":5,"through_all":true}],"file":"F04a.par","parts":[{"id":"F04a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"},{"type":"hole","at":[0,0,10],"on_face":{"face":{"contains":[0,0,10],"normal":"+Z"}},"hole_type":"simple","dia":5,"through_all":true}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F04a","views":[{"type":"base","orientation":"Front","scale":"1:1"},{"type":"section","label":"A-A","line":{"x":0,"direction":"vertical"},"placement":"beside"}],"dimensions":[{"view":"A-A","type":"linear","value":5,"across":"hole"}],"note":null,"parts_list":null,"balloons":[],"centerlines":[{"view":"A-A","axis":"hole"}]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D04a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":9608.63,"bbox":[[0,0,0],[40,30,30]]}},{"id":"D05a","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"D04a","stem":"D04a","kind":"part","ops":[{"type":"sketch","plane":"XZ","entities":[{"type":"line","a":[0,0,0],"b":[40,0,0]},{"type":"line","a":[40,0,0],"b":[40,0,5]},{"type":"line","a":[40,0,5],"b":[5,0,5]},{"type":"line","a":[5,0,5],"b":[5,0,30]},{"type":"line","a":[5,0,30],"b":[0,0,30]},{"type":"line","a":[0,0,30],"b":[0,0,0]}],"dims":true},{"type":"extrude","profile":"last","distance":30,"direction":"+","op":"new","extent":"distance","axis":"Y"},{"type":"hole","at":[25,15,5],"on_face":{"face":{"contains":[25,15,5],"normal":"+Z"}},"hole_type":"simple","dia":6,"through_all":true}],"file":"D04a.par","parts":[{"id":"D04a","ops":[{"type":"sketch","plane":"XZ","entities":[{"type":"line","a":[0,0,0],"b":[40,0,0]},{"type":"line","a":[40,0,0],"b":[40,0,5]},{"type":"line","a":[40,0,5],"b":[5,0,5]},{"type":"line","a":[5,0,5],"b":[5,0,30]},{"type":"line","a":[5,0,30],"b":[0,0,30]},{"type":"line","a":[0,0,30],"b":[0,0,0]}],"dims":true},{"type":"extrude","profile":"last","distance":30,"direction":"+","op":"new","extent":"distance","axis":"Y"},{"type":"hole","at":[25,15,5],"on_face":{"face":{"contains":[25,15,5],"normal":"+Z"}},"hole_type":"simple","dia":6,"through_all":true}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"D04a","views":[{"type":"base","orientation":"show_L","scale":"1:1"},{"type":"projected","direction":"vertical"},{"type":"projected","direction":"beside"}],"dimensions":[{"type":"linear","value":40,"between":[[0,0,0],[40,0,0]]},{"type":"linear","value":30,"between":[[0,0,0],[0,0,30]]},{"type":"linear","value":5,"between":[[40,0,0],[40,0,5]]},{"type":"linear","value":25,"between":[[0,15,5],[25,15,5]]}],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":{"format":"DXF","version":[2018,2000],"scale":"1:1","text":"not_exploded"},"edit":null,"update":false}},{"id":"D06a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":21214.6,"bbox":[[0,0,0],[60,40,10]]}},{"id":"D07a","scripted":false,"why_not":"The radius dimension: Dimensions.AddRadius and Dimensions.AddRadialDiameter on the view circle both raise the TabletPC inking error (Solid Edge 2026 raised \"TabletPC inking error code. Initialization failure\" (HRESULT 0x80040223) on the test machine, also after Activate on the document and the sheet); Dimensions.AddCircularDiameter works but reads the diameter (10 mm), not the radius 5 the recipe asks for, and AddDistanceBetweenObjects from the centre is a linear dimension, not a radius","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{}},{"id":"D08a","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F10a","stem":"F10a","kind":"assembly","ops":[{"type":"assembly","component":{"name":"block","grounded":true,"ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}},{"type":"assembly","component":{"name":"pin","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"circle","c":[0,0,0],"r":2.5}],"dims":true},{"type":"extrude","profile":"last","distance":20,"direction":"+","op":"new","extent":"distance"}]}},{"type":"app_specific","app":"fusion","op":"joint","params":{"type":"rigid","a":{"component":"pin","at":[0,0,0]},"b":{"component":"block","at":[0,0,10]},"axis":"Z"}}],"file":"F10a.asm","parts":[{"id":"F10a-block","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]},{"id":"F10a-pin","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"circle","c":[0,0,0],"r":2.5}],"dims":true},{"type":"extrude","profile":"last","distance":20,"direction":"+","op":"new","extent":"distance"}]}],"components":[{"name":"block","file":"F10a-block.par","at":[0,0,0],"grounded":true},{"name":"pin","file":"F10a-pin.par","at":[0,0,10],"grounded":false}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F10a","views":[{"type":"base","orientation":"Front","scale":"1:1"}],"dimensions":[],"note":null,"parts_list":{"placement":"top_right"},"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D08b","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F10a","stem":"F10a","kind":"assembly","ops":[{"type":"assembly","component":{"name":"block","grounded":true,"ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}},{"type":"assembly","component":{"name":"pin","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"circle","c":[0,0,0],"r":2.5}],"dims":true},{"type":"extrude","profile":"last","distance":20,"direction":"+","op":"new","extent":"distance"}]}},{"type":"app_specific","app":"fusion","op":"joint","params":{"type":"rigid","a":{"component":"pin","at":[0,0,0]},"b":{"component":"block","at":[0,0,10]},"axis":"Z"}}],"file":"F10a.asm","parts":[{"id":"F10a-block","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]},{"id":"F10a-pin","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"circle","c":[0,0,0],"r":2.5}],"dims":true},{"type":"extrude","profile":"last","distance":20,"direction":"+","op":"new","extent":"distance"}]}],"components":[{"name":"block","file":"F10a-block.par","at":[0,0,0],"grounded":true},{"name":"pin","file":"F10a-pin.par","at":[0,0,10],"grounded":false}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F10a","views":[{"type":"base","orientation":"Front","scale":"1:1"}],"dimensions":[],"note":null,"parts_list":{"placement":"top_right"},"balloons":["block","pin"],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D09a","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"D09-part","stem":"D09a-D09-part","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"D09a-D09-part.par","parts":[{"id":"D09a-D09-part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"D09-part","views":[{"type":"base","orientation":"Front","scale":"1:1"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D09b","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"D09-part","stem":"D09b-D09-part","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"D09b-D09-part.par","parts":[{"id":"D09b-D09-part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"D09-part","views":[{"type":"base","orientation":"Front","scale":"1:1"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":{"name":"D09-part","feature":"extrude","distance":12},"update":true}}]
'@
[SolidEdgeFixtureBuilder]::Run($OutputFolder, $designs)
Add-Type -AssemblyName System.IO.Compression.FileSystem
$run = [SolidEdgeFixtureBuilder]::RunFolder
[IO.Compression.ZipFile]::CreateFromDirectory($run, ($run + '.zip'), [IO.Compression.CompressionLevel]::Optimal, $true)
$zip = $run + '.zip'
$rows = @()
# Windows PowerShell 5.1 hands a JSON array on as ONE object; the second pipeline unrolls it, so the counts below are per recipe.
try { $rows = @((Get-Content -Raw -Path (Join-Path $run 'results.json') | ConvertFrom-Json) | ForEach-Object { $_ }) } catch { }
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
