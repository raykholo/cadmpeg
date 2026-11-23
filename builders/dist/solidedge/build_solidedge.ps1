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
    Public Const BuilderVersion As String = "2026.11.23.9"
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
        CompareNumber(misses,"assembly components",doc.Occurrences.Count,components,0)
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
    Private Sub SuppressOccurrence(ByVal occurrence As Object, ByVal suppress As Boolean)
1074: Dim variable As Object=If(CBool(occurrence.HasSuppressionVariable()),occurrence.GetSuppressionVariable(),occurrence.AddSuppressionVariable())
        variable.Suppress=suppress
1076: If CBool(variable.Suppress)<>suppress Then Throw New Exception("Occurrence suppression did not persist")
    End Sub
    Private Sub AssemblyState(ByVal doc As Object, ByVal occurrences As Array, ByVal name As String, ByVal active As String, ByVal modelState As Boolean)
1079: BlankProperties(doc)
        doc.Save()
1081: If modelState Then
            stepName="CreateFamilyFile"
            doc.CreateFamilyFile("master",name,False)
1084: Dim members As Object=doc.AssemblyFamilyMembers
            stepName="Family.ActivateMember/second"
            members.ActivateMember(name)
            For Each occurrence As Object In occurrences
                stepName="Family.ExcludeObject"
                members.Item(name).ExcludeObject(occurrence)
            Next
            stepName="Family.ActivateMember/final"
            members.ActivateMember(active)
1093: If CStr(members.ActiveMember)<>active Then Throw New Exception("Assembly member activation did not persist")
        Else
            ' Measured on Solid Edge 2026 (z87, 2026-11-23): Configurations.Apply changes the occurrences' display state only when Solid Edge
            ' has a visible window. Hidden (Application.Visible = False) every occurrence stays Visible = True after Apply, so the view
            ' representation cannot be applied and read back; the recipe is then reported as not scripted, never as built.
1098: If Not CBool(doc.Application.Visible) Then
1099: Dim hidden As New Exception("View representations need a visible Solid Edge window: with Application.Visible = False, Configurations.Apply leaves every occurrence Visible = True (measured on Solid Edge 2026), so the hidden view cannot be applied and read back. Start Solid Edge visibly to build this recipe")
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
1115: If CBool(occurrence.Visible)<>(active="Default") Then Throw New Exception("View representation visibility did not persist")
            Next
        End If
    End Sub

    Private Function MultiFlange(ByVal doc As Object, ByVal model As Object, ByVal payload As String, ByVal thickness As Double, ByVal radius As Double, ByVal neutral As Double) As Object
1121: Dim serializer As New JavaScriptSerializer(),settings As Object=serializer.DeserializeObject(payload)
1122: Dim originalLow(2),originalHigh(2) As Double:model.Body.GetExactRange(originalLow,originalHigh)
1123: If settings.ContainsKey("bend_radius") Then radius=CDbl(settings("bend_radius"))/1000
        For Each selector As Object In settings("edges")
            stepName="multi-edge MultiEdgeFlanges.Add"
1126: Dim geometry As Object=selector("edge"),point As Object=geometry("through")
1127: Dim edge As Object=EdgeAt(model,CDbl(point(0))/1000,CDbl(point(1))/1000,CDbl(point(2))/1000,"XYZ".IndexOf(CStr(geometry("dir"))))
1128: Dim before As Double=BodyVolume(doc),m As Object=System.Reflection.Missing.Value
1129: Dim feature As Object=InvokeMultiEdgeFlange(model.MultiEdgeFlanges,New Object(){1,New Object(){edge},If(CStr(settings("direction"))="+Z",2,1),CDbl(settings("height"))/1000,m,m,ApiConstant("FeaturePropertyConstants","igOutsideDimension"),m,m,m,m,m,m,m,m,CDbl(settings("angle"))*Math.PI/180,134,m,m,m,m,m,m,m,m,m})
            CheckFeature(doc,feature,before,"add","multi flange edge",False)
1131: Dim grownLow(2),grownHigh(2) As Double:model.Body.GetExactRange(grownLow,grownHigh)
1132: Dim z1 As Double=grownLow(2),z2 As Double=grownHigh(2)
1133: If CStr(settings("direction"))="+Z" AndAlso (z2<=originalHigh(2)+0.0000001 OrElse z1<originalLow(2)-0.0000001) Then Throw New Exception("Multi-edge flange direction differs from +Z")
1134: Dim relief As String=If(settings.ContainsKey("bend_relief"),CStr(settings("bend_relief")),"default")
1135: Dim width As Double=-1
1136: If settings.ContainsKey("bend_relief_width") AndAlso Not TypeOf settings("bend_relief_width") Is String Then width=CDbl(settings("bend_relief_width"))/1000
1137: If relief<>"default" OrElse width>=0 Then FlangeRelief(feature,relief,width,-1)
        Next
        stepName="CloseCorners.Add/base thickness edge"
1140: Dim input As Object=EdgeAt(model,originalHigh(0)-radius-thickness,originalHigh(1)-radius-thickness,(originalLow(2)+originalHigh(2))/2,2)
1141: Dim treatment As Integer
        Select Case CStr(settings("corner_relief"))
        Case "round":treatment=5
        Case "square":treatment=8
        Case "tear":treatment=4
        Case Else:Throw New Exception("Unknown corner relief shape")
        End Select
1148: Dim size As Double=CDbl(settings("corner_relief_size"))/1000,gap As Double=CDbl(settings("corner_gap"))/1000
1149: Dim previous As Double=BodyVolume(doc)
1150: Dim corner As Object=ApiType("CloseCorners").GetMethod("Add").Invoke(model.CloseCorners,New Object(){input,1,treatment,size,gap,0.5,0.0,size,Math.PI/4})
1151: If CInt(corner.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Corner relief Status=" & corner.Status)
        CheckFeature(doc,corner,previous,"change","corner relief",False)
1153: If CInt(corner.TreatmentType)<>treatment OrElse Math.Abs(CDbl(corner.CornerGap)-gap)>0.000000001 Then Throw New Exception("Corner relief type/gap differs from recipe")
1154: If treatment=5 AndAlso Math.Abs(CDbl(corner.TreatmentDiameter)-size)>0.000000001 Then Throw New Exception("Corner relief diameter differs from recipe")
1155: If treatment=8 AndAlso Math.Abs(CDbl(corner.SquareSize)-size)>0.000000001 Then Throw New Exception("Square corner relief size differs from recipe")
1156: Return corner
    End Function

    Private Function MakeHem(ByVal doc As Object, ByVal model As Object, ByVal kind As String, ByVal direction As String, ByVal gap As Double, ByVal length As Double, ByVal thickness As Double, ByVal neutral As Double) As Object
        stepName="Hems.Add"
1161: Dim low(2),high(2) As Double:model.Body.GetExactRange(low,high)
1162: Dim y As Double=If(direction="-Y",high(1)-thickness,high(1))
1163: Dim edge As Object=EdgeAt(model,(low(0)+high(0))/2,y,high(2),0)
1164: Dim radius As Double,straight As Double,hemType As Integer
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
1176: Throw New Exception("Unknown hem type " & kind)
        End Select
1178: If radius<=0 OrElse straight<=0 Then Throw New Exception("Invalid hem radius or straight length")
1179: Dim method As System.Reflection.MethodInfo=ApiType("Hems").GetMethod("Add")
1180: Dim args As Object()={edge,hemType,radius,straight,9,11,14,thickness/2,4*thickness,1.5*Math.PI,0.0,thickness,thickness,neutral}
1181: Dim feature As Object=method.Invoke(model.Hems,BindFlangeArguments(method,args))
1182: If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Hem feature Status=" & feature.Status & "; type=" & hemType & ", radius=" & radius & ", straight=" & straight)
1183: Dim afterLow(2),afterHigh(2) As Double:model.Body.GetExactRange(afterLow,afterHigh)
1184: If direction="-Y" AndAlso afterHigh(1)>high(1)+0.0000001 Then Throw New Exception("Hem grew in +Y; expected -Y")
1185: If direction="+Y" AndAlso afterHigh(1)<=high(1)+0.0000001 Then Throw New Exception("Hem did not grow in +Y")
1186: Return feature
    End Function

    Private Function UpperFlangeBounds(ByVal model As Object) As Double()
1190: Dim bodyLow(2),bodyHigh(2) As Double
        model.Body.GetExactRange(bodyLow,bodyHigh)
1192: Dim matches As New List(Of Double())(),faces As Object=model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(faces.Count)
1194: Dim low(2),high(2) As Double
            faces.Item(i).GetRange(low,high)
1196: If Math.Abs(low(1)-bodyHigh(1))<0.0000001 AndAlso Math.Abs(high(1)-bodyHigh(1))<0.0000001 AndAlso high(2)>0.01 AndAlso high(0)-low(0)>0.0000001 Then matches.Add(New Double(){low(0),high(0)})
        Next
1198: If matches.Count<>1 Then Throw New Exception("Partial flange outer face expected one match; measured " & matches.Count)
1199: Return matches(0)
    End Function
    Private Sub PartialFlange(ByVal doc As Object, ByVal model As Object, ByVal firstOffset As Double, ByVal width As Double, ByVal secondOffset As Double)
        stepName="partial flange extent"
        ' The extent was set in the MultiEdgeFlanges.Add call (this edge type has no editable width variables); read it
        ' back from the faces of the body: the flange's outer face must span the requested x range.
1205: Dim low(2),high(2) As Double:model.Body.GetExactRange(low,high)
1206: Dim span As Double=high(0)-low(0)
1207: Dim wantedHigh As Double=If(width>=0,firstOffset+width,span-secondOffset)
1208: Dim actual() As Double=UpperFlangeBounds(model)
1209: If Math.Abs(actual(0)-(low(0)+firstOffset))>0.0000001 OrElse Math.Abs(actual(1)-(low(0)+wantedHigh))>0.0000001 Then Throw New Exception("Partial flange X bounds: measured " & actual(0)*1000 & "," & actual(1)*1000 & "; expected " & (low(0)+firstOffset)*1000 & "," & (low(0)+wantedHigh)*1000 & " mm")
        ' CheckFeature already gated the Status and the volume. Installed 2026 CE sometimes raises E_FAIL when a feature's
        ' Status is read right after the add, so this second read is best effort: the face bounds above are the gate.
1212: Dim healthy As Integer = -1
        For attempt As Integer = 1 To 3
            Try
                healthy = CInt(model.MultiEdgeFlanges.Item(model.MultiEdgeFlanges.Count).Status)
                Exit For
            Catch ex As Exception
                LogMessage("Partial flange Status unreadable (attempt " & CStr(attempt) & "): " & SafeError(ex))
                System.Threading.Thread.Sleep(300)
            End Try
        Next
1222: If healthy <> -1 AndAlso healthy <> CInt(ApiConstant("FeatureStatusConstants","igFeatureOK")) Then Throw New Exception("Partial flange edit left an unhealthy feature")
    End Sub
    Private Sub MakeFlatPattern(ByVal doc As Object, ByVal model As Object)
        stepName="FlatPatternModels.Add"
1226: Dim flat As Object=doc.FlatPatternModels.Add(model)
1227: Dim edge As Object=EdgeAt(model,0.05,0,0,0)
1228: Dim face As Object=FaceAt(model,0.05,0.03,0.002,0,0,1)
1229: Dim method As System.Reflection.MethodInfo=ApiType("FlatPatterns").GetMethod("Add")
        stepName="FlatPatterns.Add"
1231: Dim feature As Object=method.Invoke(flat.FlatPatterns,New Object(){edge,face,edge.StartVertex,0})
1232: If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Flat pattern feature Status=" & feature.Status)
1233: Dim low(2),high(2) As Double
        flat.Body.GetExactRange(low,high)
1235: If (high(0)-low(0))*(high(1)-low(1))*(high(2)-low(2))<=0 Then Throw New Exception("Flat pattern has no solid bounds")
        model.MakeActive()
1237: If Not CBool(model.IsModelActive) Then Throw New Exception("Folded model did not reactivate")
    End Sub

    Private contourNote As String = ""
    Private Function InvokeTyped(ByVal owner As Object, ByVal typeName As String, ByVal member As String, ByVal values As Object()) As Object
1242: Dim method As System.Reflection.MethodInfo = ApiType(typeName).GetMethod(member)
1243: If method Is Nothing Then Throw New Exception("Installed " & typeName & "." & member & " signature missing")
1244: If method.GetParameters().Length <> values.Length Then Throw New Exception(typeName & "." & member & " has " & CStr(method.GetParameters().Length) & " parameters; expected " & CStr(values.Length))
1245: Return method.Invoke(owner, BindFlangeArguments(method, values))
    End Function
    ' Contour flange as the first feature. The L profile is the outer face when the thickness goes to the inside of the
    ' corner and the inner face when it goes to the outside; both cross sections are computed here from the legs, the
    ' bend radius and the thickness, and the measured volume and bounds must equal one of them. Real z87 run
    ' (2026-11-22): thickness inside gave 6171.327 mm3 and bounds x 0..50, z 0..30; outside 6491.327 and z -2..30, x to 52.
    Private Sub CheckContourBase(ByVal doc As Object, ByVal model As Object, ByVal legA As Double, ByVal legB As Double, ByVal width As Double, ByVal thickness As Double, ByVal radius As Double)
        stepName="contour flange geometry"
1253: Dim measured As Double=ExactVolume(model.Body)
1254: Dim bend As Double=(Math.PI/2)*(radius+thickness/2)
1255: Dim inside As Double=width*thickness*((legA-radius-thickness)+(legB-radius-thickness)+bend)
1256: Dim outside As Double=width*thickness*((legA-radius)+(legB-radius)+bend)
1257: Dim low(2),high(2) As Double:model.Body.GetExactRange(low,high)
1258: Dim insideBox As Boolean=Math.Abs(low(2))<0.0000001 AndAlso Math.Abs(high(0)-legA)<0.0000001
1259: Dim outsideBox As Boolean=Math.Abs(low(2)+thickness)<0.0000001 AndAlso Math.Abs(high(0)-legA-thickness)<0.0000001
1260: If insideBox AndAlso Math.Abs(measured-inside)<=inside*0.0001 Then
            contourNote="thickness inside the corner"
        ElseIf outsideBox AndAlso Math.Abs(measured-outside)<=outside*0.0001 Then
            contourNote="thickness outside the corner"
        Else
1265: Throw New Exception("Contour flange volume " & CStr(measured*1000000000.0) & " mm3 matches neither side of the L: inside " & CStr(inside*1000000000.0) & ", outside " & CStr(outside*1000000000.0))
        End If
1267: If Math.Abs(high(1)-low(1)-width)>0.0000001 Then Throw New Exception("Contour flange width " & CStr((high(1)-low(1))*1000) & " mm; expected " & CStr(width*1000))
        LogMessage("Contour flange: " & contourNote)
    End Sub
    ' The flange's bend: the first of its two cylindrical faces (inner and outer). Unbends.Add takes one bend face and
    ' unfolds the whole bend (real run: S11a volume 15390.619, flat y to 76.953).
    Private Function BendFace(ByVal model As Object) As Object
        stepName="bend face lookup"
1274: Dim found As New List(Of Object)()
1275: Dim faces As Object=model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(faces.Count)
1277: Dim face As Object=faces.Item(i)
1278: If IsBendFace(face) Then found.Add(face)
        Next
1280: If found.Count<>2 Then Throw New Exception("Expected the inner and outer bend face of one bend; found " & CStr(found.Count))
1281: Return found(0)
    End Function
    ' The flat face of an unfolded bend zone: a planar face on the top plane (z = thickness) that is narrower than 10 mm along y.
    ' Rebends.Add takes this one face and folds the whole bend back (real run on Solid Edge 2026).
    Private Function FlatBendFace(ByVal model As Object, ByVal thickness As Double) As Object
        stepName="flat bend face lookup"
1287: Dim found As New List(Of Object)()
1288: Dim faces As Object=model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(faces.Count)
1290: Dim face As Object=faces.Item(i)
1291: Dim low(2),high(2) As Double
1292: face.GetRange(low,high)
1293: If high(2)-low(2)<0.0000001 AndAlso Math.Abs(low(2)-thickness)<0.0000001 AndAlso high(1)-low(1)>0.0001 AndAlso high(1)-low(1)<0.01 Then found.Add(face)
        Next
1295: If found.Count=0 Then Throw New Exception("No flat bend face on the unfolded sheet")
1296: Return found(0)
    End Function
    Private Function IsBendFace(ByVal face As Object) As Boolean
1299: Dim low(2),high(2) As Double
1300: face.GetRange(low,high)
1301: Dim spans As Integer=0
        For k As Integer=0 To 2
1303: If high(k)-low(k)>0.0000001 Then spans+=1
        Next
        ' a planar face of this part is flat in one axis; a bend face is curved in two
1306: Dim a1 As Double=high(1)-low(1),a2 As Double=high(2)-low(2),a0 As Double=high(0)-low(0)
1307: Return spans=3 OrElse (spans=2 AndAlso a0>0.0000001 AndAlso a1>0.0000001 AndAlso a2>0.0000001)
    End Function

    Private Function ParametricPlate(ByVal doc As Object, ByVal name As String, ByVal width As Double, ByVal height As Double, ByVal distance As Double, ByVal expression As String) As Object
        stepName="Variables.Add/plate_w"
1312: Dim variable As Object=doc.Variables.Add(name,width.ToString("R",Globalization.CultureInfo.InvariantCulture) & " mm",1)
1313: Dim profile As Object=doc.ProfileSets.Add().Profiles.Add(BasePlane(doc,"XY"))
1314: Dim points As Double(,)={{-width/2000,-height/2000},{width/2000,-height/2000},{width/2000,height/2000},{-width/2000,height/2000}}
1315: Dim lines(3) As Object
        For i As Integer=0 To 3
1317: Dim j As Integer=(i+1) Mod 4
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
1329: Dim dimension As Object=profile.Dimensions.AddLength(lines(0))
        dimension.Value=width/1000
        dimension.Formula=name
1332: If CInt(profile.End(1))<>0 Then Throw New Exception("Parametric rectangle invalid")
1333: Dim profiles As Array=TypedArray("Profile",New Object(){profile})
1334: Dim model As Object=doc.Models.AddFiniteExtrudedProtrusion(1,profiles,PlaneSide(profile.Plane,2,2),distance/1000)
        stepName="depth variable query"
1336: Dim variables As Object=doc.Variables.Query("*")
1337: Dim bound As Integer=0
        For i As Integer=1 To CInt(variables.Count)
1339: Dim candidate As Object=variables.Item(i)
            Try
1341: Dim variableName As String=CStr(doc.Variables.GetName(candidate))
1342: If variableName<>name AndAlso Math.Abs(CDbl(candidate.Value)-distance/1000)<0.000000001 Then
1343: candidate.Formula=expression
1344: If CStr(candidate.Formula).Replace(" ","").ToLowerInvariant()<>expression.Replace(" ","").ToLowerInvariant() Then Throw New Exception("Depth formula did not persist")
                    bound+=1
                End If
            Catch ex As System.MissingMemberException
                ' Query can include non-numeric table rows; those cannot be depth dimensions.
            End Try
        Next
1351: If bound<>1 Then Throw New Exception("Depth expression expected one dimension; bound " & bound)
1352: If Math.Abs(CDbl(variable.Value)-width/1000)>0.000000001 OrElse CStr(dimension.Formula).ToLowerInvariant()<>name.ToLowerInvariant() Then Throw New Exception("Native width parameter binding differs from recipe")
1353: Return model
    End Function

    Private Sub FlangeRelief(ByVal feature As Object, ByVal relief As String, ByVal width As Double, ByVal depth As Double)
1357: If relief<>"default" Then
1358: Dim value As Integer=ApiConstant("FlangeFeatureConstants",If(relief="round","seFlangeBendReliefRound","seFlangeBendReliefSquare"))
            stepName="FlangeRelief/Type"
            feature.BendReliefType=value
1361: If CInt(feature.BendReliefType)<>value Then Throw New Exception("Flange relief type did not persist")
        End If
1363: If width>=0 Then
            stepName="FlangeRelief/UseGlobalWidth"
            feature.UseGlobalBendReliefWidth=False
            stepName="FlangeRelief/Width"
            feature.BendReliefWidth=width
1368: If Math.Abs(CDbl(feature.BendReliefWidth)-width)>0.00000001 Then Throw New Exception("Flange relief width did not persist")
        End If
1370: If depth>=0 Then
            feature.UseGlobalBendReliefDepth=False
            stepName="FlangeRelief/Depth"
            feature.BendReliefDepth=depth
1374: If Math.Abs(CDbl(feature.BendReliefDepth)-depth)>0.00000001 Then Throw New Exception("Flange relief depth did not persist")
        End If
1376: If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Flange relief edit left unhealthy feature Status=" & feature.Status)
    End Sub

    Private Sub ApplyAppearance(ByVal doc As Object, ByVal target As Object, ByVal color As String, ByVal kind As String)
        stepName="FaceStyles.Add"
1381: Dim parent As String = ""
1382: Dim style As Object=Nothing
        Try
            style=doc.FaceStyles.Item("FixtureBuilderSE_" & color)
        Catch ex As Exception
            style=doc.FaceStyles.Add("FixtureBuilderSE_" & color,parent)
        End Try
1388: Dim red As Single = If(color = "red", CSng(1), CSng(0)), blue As Single = If(color = "blue", CSng(1), CSng(0))
1389: Dim green As Single = If(color = "green", CSng(1), CSng(0))
        stepName="FaceStyle.SetDiffuse"
        style.SetDiffuse(red, green, blue)
        stepName="ApplyAppearance/" & kind
1393: If kind = "model" Then
            ApiType("Body").GetProperty("Style").SetValue(target.Body, style, Nothing)
        ElseIf kind = "occurrence" Then
            ApiType("Occurrence").GetProperty("FaceStyle").SetValue(target, style, Nothing)
        Else
            ApiType("Face").GetProperty("Style").SetValue(target, style, Nothing)
        End If
1400: Dim assigned As Object
1401: If kind="model" Then
            assigned=ApiType("Body").GetProperty("Style").GetValue(target.Body,Nothing)
        ElseIf kind="occurrence" Then
            assigned=ApiType("Occurrence").GetProperty("FaceStyle").GetValue(target,Nothing)
        Else
            assigned=ApiType("Face").GetProperty("Style").GetValue(target,Nothing)
        End If
1408: Dim r, g, b As Single
        assigned.GetDiffuse(r,g,b)
1410: If Math.Abs(r-red) > 0.00001 OrElse Math.Abs(g-green) > 0.00001 OrElse Math.Abs(b-blue) > 0.00001 Then Throw New Exception("Appearance did not retain requested RGB")
    End Sub

    Private Function Dependency(ByVal id As String) As String
        Try
1415: Dim filename As String = Path.Combine(RunFolder, id & ".par")
1416: If Not File.Exists(filename) Then Throw New Exception("Missing successful native dependency " & id)
1417: Return filename
        Catch ex As Exception
1419: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Sub ClearInitialRelations(ByVal occurrence As Object)
        Try
        ' Newly inserted occurrence has no user relations; remove automatic ground.
        For i As Integer = occurrence.Relations3d.Count To 1 Step -1
1427: occurrence.Relations3d.Item(i).Delete()
        Next
        Catch ex As Exception
1430: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Function SafeError(ByVal ex As Exception) As String
        While ex.InnerException IsNot Nothing
            ex = ex.InnerException
        End While
1438: Dim message As String = ex.Message
        message = System.Text.RegularExpressions.Regex.Replace(message, "(?i)[A-Z]:\\[^\r\n""<>|]*|\\\\[^\r\n""<>|]+", "<path>")
        message = System.Text.RegularExpressions.Regex.Replace(message, "/(?:[^\s/]+/)+[^\s]*", "<path>")
        For Each value As String In New String() {Environment.UserName, Environment.MachineName}
1442: If value.Length > 0 Then message = System.Text.RegularExpressions.Regex.Replace(message, "(?i)\b" & System.Text.RegularExpressions.Regex.Escape(value) & "\b", "<private>")
        Next
1444: Return message
    End Function

    Private Sub BlankProperties(ByVal doc As Object)
1448: Dim sets As Object = doc.Properties
1449: Dim summary As Object = doc.SummaryInfo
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
1464: If prop Is Nothing Then Continue For
                Try
1466: Dim key As String = CStr(prop.Name).Replace(" ", "").Replace("-", "").ToLowerInvariant()
1467: If New List(Of String)(New String() {"author", "company", "lastauthor", "lastsavedby", "manager", "username", "hardware"}).Contains(key) Then prop.Value = ""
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
1479: Dim low() As Double = {Double.PositiveInfinity, Double.PositiveInfinity, Double.PositiveInfinity}
1480: Dim high() As Double = {Double.NegativeInfinity, Double.NegativeInfinity, Double.NegativeInfinity}
1481: Dim volume As Double = 0, bodies As Integer = 0, faces As Integer = 0, edges As Integer = 0
1482: Dim vertices As New SortedSet(Of String)()
1483: Dim readable As New List(Of Object)()
        For i As Integer = 1 To CInt(doc.Models.Count)
            Try
1486: Dim candidate As Object = doc.Models.Item(i).Body
1487: Dim probe(2), probe2(2) As Double
1488: candidate.GetExactRange(probe, probe2)
                readable.Add(candidate)
            Catch readFailure As System.Runtime.InteropServices.COMException
                LogMessage("model " & CStr(i) & " has no readable body; skipped in the measurement")
            End Try
        Next
        For Each body As Object In readable
1495: Dim a(2), b(2) As Double
            body.GetExactRange(a, b)
            ' Measured on z87: with several bodies the exact physical-properties call reports the whole part for each body,
            ' so each body is read with its own Body.Volume (exact for planar and cylindrical solids) instead.
            volume += If(readable.Count > 1, CDbl(body.Volume), ExactVolume(body)) * 1000000000.0
            bodies += 1
            faces += CInt(body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll")).Count)
            edges += CInt(body.Edges(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll")).Count)
            For j As Integer=1 To CInt(body.Vertices.Count)
1504: Dim point(2) As Double
                body.Vertices.Item(j).GetPointData(point)
                vertices.Add(String.Join(",",Array.ConvertAll(point,Function(v) Math.Round(v*1000,6).ToString("F6",Globalization.CultureInfo.InvariantCulture))))
            Next
            For k As Integer = 0 To 2
                low(k) = Math.Min(low(k), a(k) * 1000.0)
                high(k) = Math.Max(high(k), b(k) * 1000.0)
            Next
        Next
1513: If bodies = 0 OrElse Double.IsNaN(volume) OrElse Double.IsInfinity(volume) OrElse volume <= 0 Then Throw New Exception("Invalid measured solid volume")
        For k As Integer = 0 To 2
1515: If Double.IsNaN(low(k)) OrElse Double.IsInfinity(low(k)) OrElse Double.IsNaN(high(k)) OrElse Double.IsInfinity(high(k)) OrElse low(k) > high(k) Then Throw New Exception("Invalid measured bounds")
        Next
1517: Dim fingerprint As String
        Using hash As System.Security.Cryptography.SHA256=System.Security.Cryptography.SHA256.Create()
            fingerprint=Convert.ToBase64String(hash.ComputeHash(System.Text.Encoding.UTF8.GetBytes(String.Join(";",vertices))))
        End Using
1521: Return New Dictionary(Of String, Object) From {{"vertex_fingerprint",fingerprint},{"volume", volume}, {"bbox", New Object() {low, high}}, {"size", New Double() {high(0)-low(0), high(1)-low(1), high(2)-low(2)}}, {"bodies", bodies}, {"faces", faces}, {"edges", edges}}
    End Function
    Private acceptedMeasurements As New Dictionary(Of String,Dictionary(Of String,Object))()
    Private Sub MeasureSheet(ByVal doc As Object, ByVal measured As Dictionary(Of String,Object))
1525: Dim settings As New Dictionary(Of String,Object)()
        For Each entry As String() In New String()(){New String(){"thickness","seSheetMetalGlobalMaterialThickness"},New String(){"bend_radius","seSheetMetalGlobalBendRadius"},New String(){"k_factor","seSheetMetalGlobalNeutralFactor"}}
1527: Dim value As Object=Nothing
            doc.GetGlobalParameter(ApiConstant("SheetMetalGlobalConstants",entry(1)),value)
            settings(entry(0))=CDbl(value)*If(entry(0)="k_factor",1,1000)
        Next
        measured("solidworks_sheet")=settings
1532: If CInt(doc.FlatPatternModels.Count)>0 Then
1533: Dim low(2),high(2) As Double
            doc.FlatPatternModels.Item(1).Body.GetExactRange(low,high)
1535: Dim sizes() As Double={(high(0)-low(0))*1000,(high(1)-low(1))*1000,(high(2)-low(2))*1000}
            Array.Sort(sizes)
            measured("flat")=New Double(){sizes(2),sizes(1)}
        End If
    End Sub
    Private Sub CompareTwin(ByVal id As String, ByVal measured As Dictionary(Of String,Object), ByVal expected As Object, ByVal misses As List(Of String))
1541: Dim baseId As String=Nothing
1542: If expected.ContainsKey("differs_from") Then baseId=id.Substring(0,id.Length-1) & CStr(expected("differs_from"))
1543: If expected.ContainsKey("manual") AndAlso (id="P05d" OrElse id="P05f") Then baseId=If(id="P05d","P05c","P05e")
1544: If baseId Is Nothing Then Return
1545: If Not acceptedMeasurements.ContainsKey(baseId) Then
            misses.Add("differs_from: measured missing successful " & baseId & ", expected own base measurement")
            Return
        End If
1549: Dim previous As Dictionary(Of String,Object)=acceptedMeasurements(baseId)
1550: Dim same As Boolean=CDbl(previous("faces"))=CDbl(measured("faces")) AndAlso Math.Abs(CDbl(previous("volume"))-CDbl(measured("volume")))<=Math.Abs(CDbl(previous("volume")))*VolumeTolerance
        For i As Integer=0 To 1
            For k As Integer=0 To 2
1553: If Math.Abs(CDbl(previous("bbox")(i)(k))-CDbl(measured("bbox")(i)(k)))>LengthTolerance Then same=False
            Next
        Next
1556: If CStr(previous("vertex_fingerprint"))<>CStr(measured("vertex_fingerprint")) Then same=False
1557: If same Then misses.Add("differs_from " & baseId & ": measured identical volume=" & measured("volume") & ", faces=" & measured("faces") & " and bounds/vertices; expected changed geometry")
    End Sub

    Private Sub CompareNumber(ByVal misses As List(Of String), ByVal label As String, ByVal actual As Object, ByVal expected As Object, ByVal tolerance As Double)
1561: If expected Is Nothing Then Return
1562: Dim a As Double = CDbl(actual), b As Double = CDbl(expected)
1563: If Double.IsNaN(a) OrElse Double.IsInfinity(a) OrElse Math.Abs(a-b) > tolerance Then misses.Add(label & ": measured " & a.ToString("R", Globalization.CultureInfo.InvariantCulture) & ", expected " & b.ToString("R", Globalization.CultureInfo.InvariantCulture))
    End Sub
    Private Function ImportTemplate(ByVal pattern As String) As String
        ' STEP import needs a template; any installed metric template of the right kind works, ANSI Metric preferred.
1567: Dim root As String = Path.Combine(Path.GetDirectoryName(programFolder), "Template")
1568: If Not Directory.Exists(root) Then Return Nothing
1569: Dim found As New List(Of String)(Directory.GetFiles(root, pattern, SearchOption.AllDirectories))
        found.Sort(StringComparer.OrdinalIgnoreCase)
        For Each candidate As String In found
1572: If candidate.IndexOf("ANSI Metric", StringComparison.OrdinalIgnoreCase) >= 0 Then Return candidate
        Next
1574: Return If(found.Count > 0, found(0), Nothing)
    End Function
    Private Function BytesContain(ByVal data As Byte(), ByVal needle As Byte()) As Boolean
        For i As Integer = 0 To data.Length - needle.Length
1578: If data(i) = needle(0) Then
1579: Dim j As Integer = 1
                While j < needle.Length AndAlso data(i + j) = needle(j)
                    j += 1
                End While
1583: If j = needle.Length Then Return True
            End If
        Next
1586: Return False
    End Function
    Private Function StepSolidCount(ByVal stepPath As String) As Integer
1589: Return System.Text.RegularExpressions.Regex.Matches(File.ReadAllText(stepPath), "=\s*MANIFOLD_SOLID_BREP\s*\(").Count
    End Function
    ' Measured on z87 (Solid Edge 2026): the STEP export of a part split into two bodies writes only one of them (E03a holds
    ' 42000 + 18000 mm3; its STEP held one 18000 solid; the Parasolid export holds both; hiding, activating, renaming or
    ' recomputing a body changes nothing). When the STEP holds fewer solids than the part has bodies, every body is exported
    ' on its own (Model.SaveBody to Parasolid, re-entered through the metric part template, saved as STEP by Solid Edge) and
    ' those solids are joined into one shape representation of one STEP file.
    Private Sub CompleteStepBodies(ByVal app As Object, ByVal doc As Object, ByVal id As String, ByVal row As Dictionary(Of String, Object))
        ' The bodies are the models MeasurePart counts: a model whose body has no readable range (the tool body an
        ' intersect consumed, E02d) is not a body of the part.
1599: Dim models As New List(Of Object)()
        For i As Integer = 1 To CInt(doc.Models.Count)
            Try
1602: Dim probe(2), probe2(2) As Double
                doc.Models.Item(i).Body.GetExactRange(probe, probe2)
                models.Add(doc.Models.Item(i))
            Catch unreadable As System.Runtime.InteropServices.COMException
            End Try
        Next
1608: Dim bodies As Integer = models.Count
1609: Dim stepPath As String = Path.Combine(RunFolder, id & ".step")
1610: If bodies <= 1 OrElse StepSolidCount(stepPath) >= bodies Then Return
1611: stepName = "STEP/each body"
1612: Dim written As Integer = StepSolidCount(stepPath)
1613: Dim template As String = ImportTemplate("*metric part.par")
1614: If template Is Nothing Then Throw New Exception("the STEP holds " & CStr(written) & " of " & CStr(bodies) & " bodies, and no installed metric part template can re-enter one body")
1615: Dim pieces As New List(Of String)()
1616: Dim scratch As New List(Of String)()
        Try
            For i As Integer = 1 To bodies
1619: Dim stem As String = Path.Combine(RunFolder, id & "-body" & CStr(i))
                models(i - 1).SaveBody(stem, System.Reflection.Missing.Value, System.Reflection.Missing.Value)
1621: Dim xt As String = stem & ".x_t"
1622: If Not File.Exists(xt) Then xt = stem
1623: If Not File.Exists(xt) Then Throw New Exception("Model.SaveBody wrote no Parasolid file for body " & CStr(i))
                scratch.Add(xt)
                scratch.Add(stem & ".log")
                scratch.Add(stem & ".step")
1627: Dim one As Object = app.Documents.OpenWithTemplate(xt, template, False)
                Try
1629: BlankProperties(one)
                    one.SaveAs(stem & ".step")
                Finally
                    one.Close(False, System.Reflection.Missing.Value, False)
                End Try
1634: If StepSolidCount(stem & ".step") <> 1 Then Throw New Exception("the STEP of body " & CStr(i) & " alone holds " & CStr(StepSolidCount(stem & ".step")) & " solids")
                pieces.Add(File.ReadAllText(stem & ".step"))
            Next
            File.WriteAllText(stepPath, MergeStepSolids(pieces), New System.Text.UTF8Encoding(False))
        Finally
            For Each f As String In scratch
                Try
1641: If File.Exists(f) Then File.Delete(f)
                Catch
                End Try
            Next
        End Try
1646: If StepSolidCount(stepPath) <> bodies Then Throw New Exception("the joined STEP holds " & CStr(StepSolidCount(stepPath)) & " solids, expected " & CStr(bodies))
        row("step_note") = "Solid Edge's STEP export wrote " & CStr(written) & " of the " & CStr(bodies) & " bodies; the STEP joins each body's own Solid Edge STEP"
        LogMessage(id & ": " & CStr(row("step_note")))
    End Sub
    ' Joins the solids of several STEP files written by Solid Edge into the first file: every entity reachable from each
    ' further MANIFOLD_SOLID_BREP is renumbered past the first file's numbers and appended, and the solids are added to the
    ' first file's ADVANCED_BREP_SHAPE_REPRESENTATION. Units and context are the first file's (every piece is a metric part).
    Private Function MergeStepSolids(ByVal texts As List(Of String)) As String
1654: Dim entityPattern As New System.Text.RegularExpressions.Regex("#(\d+)\s*=\s*(.*?);\s*(?=#\d+\s*=|ENDSEC\s*;)", System.Text.RegularExpressions.RegexOptions.Singleline)
1655: Dim refPattern As New System.Text.RegularExpressions.Regex("#(\d+)")
1656: Dim baseText As String = texts(0)
1657: Dim maxId As Integer = 0
        For Each m As System.Text.RegularExpressions.Match In entityPattern.Matches(baseText)
            maxId = Math.Max(maxId, CInt(m.Groups(1).Value))
        Next
1661: Dim added As New System.Text.StringBuilder()
1662: Dim newSolids As New List(Of String)()
        For t As Integer = 1 To texts.Count - 1
1664: Dim entities As New Dictionary(Of Integer, String)()
            For Each m As System.Text.RegularExpressions.Match In entityPattern.Matches(texts(t))
                entities(CInt(m.Groups(1).Value)) = m.Groups(2).Value
            Next
1668: Dim keep As New SortedSet(Of Integer)()
1669: Dim todo As New Stack(Of Integer)()
            For Each kv As KeyValuePair(Of Integer, String) In entities
1671: If System.Text.RegularExpressions.Regex.IsMatch(kv.Value, "^MANIFOLD_SOLID_BREP\s*\(") Then
                    todo.Push(kv.Key)
                    newSolids.Add("#" & CStr(kv.Key + maxId))
                End If
            Next
1676: If todo.Count = 0 Then Throw New Exception("a body's STEP holds no MANIFOLD_SOLID_BREP")
            While todo.Count > 0
1678: Dim n As Integer = todo.Pop()
1679: If keep.Contains(n) Then Continue While
1680: If Not entities.ContainsKey(n) Then Throw New Exception("a body's STEP refers to #" & CStr(n) & ", which it does not define")
                keep.Add(n)
                For Each r As System.Text.RegularExpressions.Match In refPattern.Matches(entities(n))
                    todo.Push(CInt(r.Groups(1).Value))
                Next
            End While
1686: Dim offset As Integer = maxId
            For Each n As Integer In keep
1688: Dim body As String = refPattern.Replace(entities(n), Function(r As System.Text.RegularExpressions.Match) "#" & CStr(CInt(r.Groups(1).Value) + offset))
                added.Append("#" & CStr(n + offset) & "=" & body & ";" & vbLf)
            Next
            For Each kv As KeyValuePair(Of Integer, String) In entities
                maxId = Math.Max(maxId, offset + kv.Key)
            Next
        Next
1695: Dim shape As New System.Text.RegularExpressions.Regex("(=\s*ADVANCED_BREP_SHAPE_REPRESENTATION\s*\(\s*'[^']*'\s*,\s*\()([^)]*)(\))")
1696: If shape.Matches(baseText).Count <> 1 Then Throw New Exception("the first body's STEP has " & CStr(shape.Matches(baseText).Count) & " ADVANCED_BREP_SHAPE_REPRESENTATION entities, expected 1")
1697: Dim merged As String = shape.Replace(baseText, Function(m As System.Text.RegularExpressions.Match) m.Groups(1).Value & m.Groups(2).Value & "," & String.Join(",", newSolids.ToArray()) & m.Groups(3).Value)
1698: Dim dataEnd As Integer = merged.LastIndexOf("ENDSEC;")
1699: If dataEnd < 0 Then Throw New Exception("the first body's STEP has no ENDSEC")
1700: Return merged.Substring(0, dataEnd) & added.ToString() & merged.Substring(dataEnd)
    End Function
    Private Sub Readback(ByVal app As Object, ByVal id As String, ByVal nativeSuffix As String, ByVal row As Dictionary(Of String, Object))
        ' Reopen what was just saved (native, then the STEP translated back in) and compare with the pre-save measurement.
1704: Dim measured As Dictionary(Of String, Object) = CType(row("measured"), Dictionary(Of String, Object))
1705: Dim report As New Dictionary(Of String, Object)()
        For Each suffix As String In New String() {nativeSuffix, ".step"}
1707: Dim doc As Object = Nothing
1708: Dim misses As New List(Of String)()
1709: Dim kind As String = If(suffix = ".step", "STEP", "native")
            Try
1711: stepName = "readback/open " & kind
1712: Dim target As String = Path.Combine(RunFolder, id & suffix)
1713: If suffix <> ".step" AndAlso nativeSuffix <> ".asm" Then
                    ' A saved part or sheet metal file always carries its solid in the PARASOLID storage (stream STREAM0.P_B, stored as UTF-16 names in the
                    ' directory). A file without it opens as an empty part (a loft once saved that way), so it never counts as built.
1716: If Not BytesContain(File.ReadAllBytes(target), System.Text.Encoding.Unicode.GetBytes("STREAM0.P_B")) Then Throw New Exception(id & " saved native file has no solid body stream (PARASOLID/STREAM0.P_B)")
                End If
1718: If suffix = ".step" Then
1719: Dim template As String = ImportTemplate(If(nativeSuffix = ".asm", "*metric assembly.asm", "*metric part.par"))
1720: If template Is Nothing Then
                        report(kind) = "skipped: no installed metric template for STEP import"
                        Continue For
                    End If
1724: doc = app.Documents.OpenWithTemplate(target, template, False)
                Else
1726: doc = app.Documents.Open(target)
                End If
1728: stepName = "readback/measure " & kind
1729: If nativeSuffix = ".asm" Then
                    ' A suppressed or excluded occurrence is not counted by the live session but is stored in the file, so a
                    ' reopened assembly may hold more occurrences, never fewer.
1732: If CInt(doc.Occurrences.Count) < CInt(measured("components")) Then misses.Add(id & " " & kind & " components: measured " & CStr(doc.Occurrences.Count) & ", expected at least " & CStr(measured("components")))
1733: If suffix <> ".step" Then CompareNumber(misses, id & " native relationships", doc.Relations3d.Count, measured("relationships"), 0)
                    report(kind) = New Dictionary(Of String, Object) From {{"components", CInt(doc.Occurrences.Count)}}
                Else
1736: Dim got As Dictionary(Of String, Object) = MeasurePart(doc)
1737: If suffix = ".step" AndAlso CInt(measured("bodies")) > 1 Then
                        ' Measured on z87: Solid Edge re-enters a STEP of several bodies as one body (Import Boolean Solids joins them), so the
                        ' reopened STEP only has to be a solid no bigger than the part; the file itself must hold one solid per body.
1740: Dim solids As Integer = StepSolidCount(target)
1741: If solids <> CInt(measured("bodies")) Then misses.Add(id & " STEP solids: " & CStr(solids) & " in the file, expected " & CStr(measured("bodies")))
1742: If CDbl(got("volume")) <= 0 OrElse CDbl(got("volume")) > CDbl(measured("volume")) * 1.0001 Then misses.Add(id & " STEP volume: measured " & CStr(got("volume")) & ", expected a solid of at most " & CStr(measured("volume")))
                        report(kind) = New Dictionary(Of String, Object) From {{"volume", got("volume")}, {"bbox", got("bbox")}, {"faces", got("faces")}, {"solids", solids}, {"note", "several-body part: the file holds one solid per body; Solid Edge re-enters it as one body, so only a size bound is checked on the reopened STEP"}}
1744: If misses.Count > 0 Then Throw New Exception("saved " & kind & " readback differs: " & String.Join("; ", misses.ToArray()))
                        Continue For
                    End If
                    CompareNumber(misses, id & " " & kind & " volume", got("volume"), measured("volume"), Math.Abs(CDbl(measured("volume"))) * 0.0001)
1748: Dim lowGot As Double() = DirectCast(DirectCast(got("bbox"), Object())(0), Double()), highGot As Double() = DirectCast(DirectCast(got("bbox"), Object())(1), Double())
1749: Dim lowWant As Double() = DirectCast(DirectCast(measured("bbox"), Object())(0), Double()), highWant As Double() = DirectCast(DirectCast(measured("bbox"), Object())(1), Double())
                    For k As Integer = 0 To 2
                        CompareNumber(misses, id & " " & kind & " bbox low[" & CStr(k) & "]", lowGot(k), lowWant(k), 0.01)
                        CompareNumber(misses, id & " " & kind & " bbox high[" & CStr(k) & "]", highGot(k), highWant(k), 0.01)
                    Next
1754: If suffix <> ".step" Then CompareNumber(misses, id & " native faces", got("faces"), measured("faces"), 0)
                    report(kind) = New Dictionary(Of String, Object) From {{"volume", got("volume")}, {"bbox", got("bbox")}, {"faces", got("faces")}}
                End If
            Finally
1758: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
            End Try
1760: If misses.Count > 0 Then Throw New Exception("saved " & kind & " readback differs: " & String.Join("; ", misses.ToArray()))
        Next
        row("readback") = report
    End Sub
    Private Function CompareExpected(ByVal measured As Dictionary(Of String, Object), ByVal expected As Object) As List(Of String)
1765: Dim misses As New List(Of String)()
1766: If expected.ContainsKey("volume") AndAlso expected("volume") IsNot Nothing Then CompareNumber(misses, "volume", measured("volume"), expected("volume"), Math.Abs(CDbl(expected("volume"))) * VolumeTolerance)
1767: If expected.ContainsKey("bbox") AndAlso expected("bbox") IsNot Nothing Then
            For i As Integer = 0 To 1
                For k As Integer = 0 To 2
                    CompareNumber(misses, "bbox[" & i & "][" & k & "]", measured("bbox")(i)(k), expected("bbox")(i)(k), LengthTolerance)
                Next
            Next
        End If
1774: If expected.ContainsKey("size") AndAlso expected("size") IsNot Nothing Then
            For k As Integer = 0 To 2
                CompareNumber(misses, "size[" & k & "]", measured("size")(k), expected("size")(k), LengthTolerance)
            Next
        End If
        For Each key As String In New String() {"bodies", "faces", "edges"}
1780: If expected.ContainsKey(key) Then CompareNumber(misses, key, measured(key), expected(key), 0)
        Next
1782: If expected.ContainsKey("solidworks_sheet") Then
1783: If Not measured.ContainsKey("solidworks_sheet") Then
                misses.Add("sheet settings: measured missing, expected native sheet settings")
            Else
                For Each key As String In New String(){"thickness","bend_radius","k_factor"}
1787: If expected("solidworks_sheet").ContainsKey(key) Then CompareNumber(misses,"sheet." & key,measured("solidworks_sheet")(key),expected("solidworks_sheet")(key),If(key="k_factor",0.00000001,LengthTolerance))
                Next
            End If
        End If
1791: If expected.ContainsKey("flat") AndAlso expected("flat") IsNot Nothing Then
1792: If Not measured.ContainsKey("flat") Then
                misses.Add("flat: measured missing, expected flat dimensions")
            Else
                For k As Integer=0 To 1
                    CompareNumber(misses,"flat[" & k & "]",measured("flat")(k),expected("flat")(k),LengthTolerance)
                Next
            End If
        End If
1800: Return misses
    End Function

    ' ---- Drawings (Draft documents). Everything below is read by the emitter from solidedge_draft.vb. Lengths are metres in the API.
    Private draftDims As New List(Of Object)()

    Private Function DNum(ByVal v As Object) As Double
1807: Return Convert.ToDouble(v, Globalization.CultureInfo.InvariantCulture)
    End Function
    Private Function DDict(ByVal v As Object) As Dictionary(Of String, Object)
1810: Return CType(v, Dictionary(Of String, Object))
    End Function
    Private Function DList(ByVal v As Object) As Object()
1813: If v Is Nothing Then Return New Object() {}
1814: Return CType(v, Object())
    End Function
    Private Function DHas(ByVal d As Dictionary(Of String, Object), ByVal key As String) As Boolean
1817: Return d.ContainsKey(key) AndAlso d(key) IsNot Nothing
    End Function
    Private Function DScale(ByVal text As Object) As Double
1820: If text Is Nothing Then Return 1.0
1821: Dim p As String() = CStr(text).Split(":"c)
1822: Return DNum(p(0)) / DNum(p(1))
    End Function
    Private Function DSheetCode(ByVal size As String, ByVal orientation As String) As Integer
1825: Dim tall As Boolean = orientation.StartsWith("portrait")
1826: If size = "A4" Then Return If(tall, 28, 29)
1827: If size = "A3" Then Return If(tall, 30, 31)
1828: If size = "Letter" Then Return If(tall, 12, 13)
1829: Throw New Exception("Sheet size " & size & " is not mapped")
    End Function
    Private Function DTemplate() As String
1832: Dim p As String = Path.Combine(Path.GetDirectoryName(programFolder), "Template", "ISO Metric", "iso metric draft.dft")
1833: If Not File.Exists(p) Then Throw New Exception("The installed Solid Edge has no ISO Metric draft template")
1834: Return p
    End Function
    Private Sub DBuildPart(ByVal app As Object, ByVal partId As String)
1837: Dim target As String = Path.Combine(RunFolder, partId & ".par")
1838: If File.Exists(target) Then Return
1839: Dim doc As Object = Nothing
        Try
1841: stepName = "draft model " & partId
            currentRecipe = partId
1843: doc = app.Documents.Add("SolidEdge.PartDocument")
1844: doc.ModelingMode = 2
            InitializeInterop(app)
1846: BuildDesign(doc, partId)
1847: BlankProperties(doc)
1848: doc.SaveAs(target)
            ' The STEP copy is the reference a reader's result is compared with, as for every other recipe.
1850: stepName = "draft model STEP " & partId
1851: BlankProperties(doc)
1852: doc.SaveAs(Path.ChangeExtension(target, ".step"))
        Finally
            currentRecipe = ""
1855: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
        End Try
    End Sub
    Private Sub DBuildModel(ByVal app As Object, ByVal model As Dictionary(Of String, Object))
        For Each part As Object In DList(model("parts"))
            DBuildPart(app, CStr(DDict(part)("id")))
        Next
1862: If CStr(model("kind")) <> "assembly" Then Return
1863: Dim target As String = Path.Combine(RunFolder, CStr(model("file")))
1864: If File.Exists(target) Then Return
1865: Dim doc As Object = Nothing
        Try
1867: stepName = "draft assembly " & CStr(model("name"))
1868: doc = app.Documents.Add("SolidEdge.AssemblyDocument")
1869: BlankProperties(doc)
1870: doc.SaveAs(target)
            For Each c As Object In DList(model("components"))
1872: Dim comp As Dictionary(Of String, Object) = DDict(c)
1873: Dim occ As Object = doc.Occurrences.AddByFilename(Dependency(Path.GetFileNameWithoutExtension(CStr(comp("file")))))
                ClearInitialRelations(occ)
1875: Dim at As Object() = DList(comp("at"))
                occ.PutTransform(DNum(at(0)) / 1000, DNum(at(1)) / 1000, DNum(at(2)) / 1000, 0, 0, 0)
1877: If CBool(comp("grounded")) Then doc.Relations3d.AddGround(occ)
            Next
1879: BlankProperties(doc)
1880: doc.SaveAs(target)
1881: stepName = "draft assembly STEP " & CStr(model("name"))
1882: BlankProperties(doc)
1883: doc.SaveAs(Path.ChangeExtension(target, ".step"))
        Finally
1885: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
        End Try
    End Sub
    Private Function DLines(ByVal view As Object) As List(Of Double())
        ' straight edges of a view: x1,y1,x2,y2 in metres in the view's own sheet frame
1890: Dim result As New List(Of Double())()
1891: Dim lines As Object = view.DVLines2d
        For i As Integer = 1 To CInt(lines.Count)
1893: Dim x1, y1, x2, y2 As Double
            lines.Item(i).GetStartPoint(x1, y1)
            lines.Item(i).GetEndPoint(x2, y2)
            result.Add(New Double() {x1, y1, x2, y2})
        Next
1898: Return result
    End Function
    Private Function DLineIndex(ByVal view As Object, ByVal horizontal As Boolean, ByVal length As Double, ByVal pick As String) As Integer
        ' index (1 based) of the horizontal or vertical edge of the wanted length; pick = min/max of the cross coordinate
1902: Dim best As Integer = 0, bestCross As Double = 0
1903: Dim all As List(Of Double()) = DLines(view)
        For i As Integer = 0 To all.Count - 1
1905: Dim l As Double() = all(i)
1906: Dim len As Double = Math.Sqrt((l(2) - l(0)) ^ 2 + (l(3) - l(1)) ^ 2)
1907: Dim isH As Boolean = Math.Abs(l(3) - l(1)) < 0.0000001
1908: Dim isV As Boolean = Math.Abs(l(2) - l(0)) < 0.0000001
1909: If Math.Abs(len - length) > 0.00001 Then Continue For
1910: If horizontal AndAlso Not isH Then Continue For
1911: If Not horizontal AndAlso Not isV Then Continue For
1912: Dim cross As Double = If(horizontal, l(1), l(0))
1913: If best = 0 OrElse (pick = "min" AndAlso cross < bestCross) OrElse (pick = "max" AndAlso cross > bestCross) Then
                best = i + 1
                bestCross = cross
            End If
        Next
1918: If best = 0 Then Throw New Exception("no " & If(horizontal, "horizontal", "vertical") & " edge of length " & CStr(Math.Round(length * 1000, 3)) & " mm in the view")
1919: Return best
    End Function
    Private Function DDump(ByVal view As Object) As String
1922: Dim parts As New List(Of String)()
        For Each l As Double() In DLines(view)
            parts.Add("(" & CStr(Math.Round(l(0) * 1000, 2)) & "," & CStr(Math.Round(l(1) * 1000, 2)) & ")-(" & CStr(Math.Round(l(2) * 1000, 2)) & "," & CStr(Math.Round(l(3) * 1000, 2)) & ")")
        Next
1926: Dim circles As Object = view.DVCircles2d
        For i As Integer = 1 To CInt(circles.Count)
1928: Dim cx, cy As Double
            circles.Item(i).GetCenterPoint(cx, cy)
            parts.Add("circle@" & CStr(Math.Round(cx * 1000, 2)) & "," & CStr(Math.Round(cy * 1000, 2)))
        Next
1932: Return String.Join(" ", parts.ToArray())
    End Function
    Private Function DDimValue(ByVal d As Object) As Double
1935: Return CDbl(d.Value)
    End Function
    Private Sub DMakeHoleCenterline(ByVal sh As Object, ByVal view As Object)
        ' The centerline of a hole seen in section: Centerlines.AddBetweenTwoParallelLines on the two wall edges (the two vertical edges closest to the view centre line).
1939: Dim all As List(Of Double()) = DLines(view)
1940: Dim first As Integer = 0, second As Integer = 0
        For i As Integer = 0 To all.Count - 1
1942: If Math.Abs(all(i)(2) - all(i)(0)) < 0.0000001 AndAlso Math.Abs(all(i)(3) - all(i)(1)) > 0.0000001 Then
1943: If first = 0 OrElse Math.Abs(all(i)(0)) < Math.Abs(all(first - 1)(0)) - 0.0000001 Then
                    second = first
                    first = i + 1
                ElseIf second = 0 OrElse Math.Abs(all(i)(0)) < Math.Abs(all(second - 1)(0)) - 0.0000001 Then
                    second = i + 1
                End If
            End If
        Next
1951: If first = 0 OrElse second = 0 Then Throw New Exception("the section view shows no pair of hole wall edges for a centerline")
        ' Measured on Solid Edge 2026: AddBetweenTwoParallelLines, AddBetweenTwoLines, AddByStart(End) and CenterMarks all raise the TabletPC
        ' inking error and leave the document unsaveable; Add with two points saves and reads back. The line runs along the hole axis (the middle
        ' of the two walls), 2 mm past the walls at both ends, in sheet coordinates (the edge lists are relative to the view origin).
1955: Dim ox, oy As Double
        view.GetOrigin(ox, oy)
1957: Dim axisX As Double = (all(first - 1)(0) + all(second - 1)(0)) / 2
1958: Dim lowY As Double = Math.Min(Math.Min(all(first - 1)(1), all(first - 1)(3)), Math.Min(all(second - 1)(1), all(second - 1)(3)))
1959: Dim highY As Double = Math.Max(Math.Max(all(first - 1)(1), all(first - 1)(3)), Math.Max(all(second - 1)(1), all(second - 1)(3)))
        sh.CenterLines.Add(ox + axisX, oy + lowY - 0.002, 0, ox + axisX, oy + highY + 0.002, 0)
    End Sub
    Private Function DMakeDimension(ByVal sh As Object, ByVal views As List(Of Object), ByVal spec As Dictionary(Of String, Object), ByVal model As String) As Dictionary(Of String, Object)
1963: Dim kind As String = CStr(spec("type"))
1964: stepName = "dimension " & kind & If(DHas(spec, "across"), " across the hole", If(DHas(spec, "between"), " between points", ""))
1965: Dim want As Double = If(DHas(spec, "value"), DNum(spec("value")), 0.0)
1966: Dim view As Object = views(0)
1967: Dim d As Object = Nothing
1968: Dim record As New Dictionary(Of String, Object) From {{"type", kind}, {"want", want}}
1969: If DHas(spec, "view") AndAlso views.Count > 1 Then view = views(views.Count - 1)
1970: If DHas(spec, "across") Then
            ' distance between the two wall edges of the hole in the section view
1972: Dim verticals As New List(Of Integer)()
1973: Dim all As List(Of Double()) = DLines(view)
            For i As Integer = 0 To all.Count - 1
1975: If Math.Abs(all(i)(2) - all(i)(0)) < 0.0000001 AndAlso Math.Abs(Math.Abs(all(i)(3) - all(i)(1)) - 0.01) < 0.00001 AndAlso Math.Abs(all(i)(0)) < want / 1000 * 0.51 Then verticals.Add(i + 1)
            Next
1977: If verticals.Count < 2 Then Throw New Exception("the section view shows " & CStr(verticals.Count) & " hole wall edges, expected 2")
1978: Dim a As Object = view.DVLines2d.Item(verticals(0)), b As Object = view.DVLines2d.Item(verticals(1))
            ' Measured on Solid Edge 2026: with keyPoint False the call reads the whole 10 mm height of the walls, not the gap between them;
            ' with keyPoint True on the lower end point of each wall it reads the gap (5 mm).
1981: Dim xa, ya, xb, yb, xe, ye As Double
            a.GetStartPoint(xa, ya)
            a.GetEndPoint(xe, ye)
1984: If ye < ya Then
                xa = xe
                ya = ye
            End If
            b.GetStartPoint(xb, yb)
            b.GetEndPoint(xe, ye)
1990: If ye < yb Then
                xb = xe
                yb = ye
            End If
            d = sh.Dimensions.AddDistanceBetweenObjects(a, xa, ya, 0, True, b, xb, yb, 0, True)
        ElseIf kind = "radius" Then
            For Each candidate As Object In views
1997: If CInt(candidate.DVCircles2d.Count) > 0 Then view = candidate
            Next
1999: Dim circles As Object = view.DVCircles2d
2000: If CInt(circles.Count) < 1 Then Throw New Exception("the view shows no circle for a radius dimension")
            d = sh.Dimensions.AddRadius(circles.Item(1))
        ElseIf kind = "angle" Then
2003: Dim all As List(Of Double()) = DLines(view)
2004: Dim topIdx As Integer = 0, slopeIdx As Integer = 0
            For i As Integer = 0 To all.Count - 1
2006: Dim l As Double() = all(i)
2007: If Math.Abs(l(3) - l(1)) < 0.0000001 AndAlso (topIdx = 0 OrElse l(1) > all(topIdx - 1)(1)) Then topIdx = i + 1
2008: If Math.Abs(l(3) - l(1)) > 0.0000001 AndAlso Math.Abs(l(2) - l(0)) > 0.0000001 Then slopeIdx = i + 1
            Next
2010: If topIdx = 0 OrElse slopeIdx = 0 Then Throw New Exception("the view has no sloped edge or top edge for an angle")
2011: Dim t As Object = view.DVLines2d.Item(topIdx), s As Object = view.DVLines2d.Item(slopeIdx)
2012: Dim tx, ty, sx, sy As Double
            t.GetStartPoint(tx, ty)
            s.GetEndPoint(sx, sy)
            d = sh.Dimensions.AddAngleBetweenObjects(t, tx, ty, 0, False, s, sx, sy, 0, False)
        ElseIf kind = "aligned" Then
2017: Dim all As List(Of Double()) = DLines(view)
2018: Dim idx As Integer = 0
            For i As Integer = 0 To all.Count - 1
2020: Dim l As Double() = all(i)
2021: If Math.Abs(l(3) - l(1)) > 0.0000001 AndAlso Math.Abs(l(2) - l(0)) > 0.0000001 Then idx = i + 1
            Next
2023: If idx = 0 Then Throw New Exception("the view shows no sloped edge")
            d = sh.Dimensions.AddLength(view.DVLines2d.Item(idx))
        ElseIf DHas(spec, "between") Then
2026: Dim p As Object() = DList(spec("between"))
2027: Dim p0 As Object() = DList(p(0)), p1 As Object() = DList(p(1))
2028: Dim dx As Double = Math.Abs(DNum(p1(0)) - DNum(p0(0))), dy As Double = Math.Abs(DNum(p1(1)) - DNum(p0(1))), dz As Double = Math.Abs(DNum(p1(2)) - DNum(p0(2)))
2029: If model = "D04a" AndAlso Math.Abs(DNum(p0(1)) - 15) < 0.001 AndAlso Math.Abs(DNum(p1(1)) - 15) < 0.001 Then
                For Each candidate As Object In views
2031: If CInt(candidate.DVCircles2d.Count) > 0 Then view = candidate
                Next
                ' hole centre from the back face (x = 0): in the top view, the left edge to the circle centre. Measured on Solid Edge 2026: keyPoint True on both
                ' objects reads the horizontal distance (25); keyPoint False on the edge reads 15 (the distance to the far edge).
2035: Dim circles As Object = view.DVCircles2d
2036: If CInt(circles.Count) < 1 Then Throw New Exception("the view shows no hole circle")
2037: Dim cx, cy As Double
                circles.Item(1).GetCenterPoint(cx, cy)
2039: Dim all As List(Of Double()) = DLines(view)
2040: Dim li As Integer = 0
                For i As Integer = 0 To all.Count - 1
2042: If Math.Abs(all(i)(2) - all(i)(0)) < 0.0000001 AndAlso (li = 0 OrElse all(i)(0) < all(li - 1)(0)) Then li = i + 1
                Next
2044: Dim le As Object = view.DVLines2d.Item(li)
2045: Dim lx, ly As Double
                le.GetStartPoint(lx, ly)
                d = sh.Dimensions.AddDistanceBetweenObjects(le, lx, cy, 0, True, circles.Item(1), cx, cy, 0, True)
            Else
                ' an edge of the model: pick the horizontal / vertical edge of that length, in the view that shows it
2050: Dim horizontal As Boolean = (dx > dz)
2051: Dim length As Double = Math.Max(dx, dz) / 1000
2052: Dim pickView As Object = view
2053: Dim index As Integer = 0
                For Each candidate As Object In views
                    Try
                        index = DLineIndex(candidate, horizontal, length, If(horizontal, "min", If(dz > 0 AndAlso Math.Abs(DNum(p0(0))) < 0.001, "min", "max")))
                        pickView = candidate
                        Exit For
                    Catch
                    End Try
                Next
2062: If index = 0 Then Throw New Exception("no view shows an edge of " & CStr(Math.Max(dx, dz)) & " mm")
                d = sh.Dimensions.AddLength(pickView.DVLines2d.Item(index))
            End If
        Else
            ' linear: width (horizontal) or height (vertical) of the view; without an axis, the bottom horizontal edge of that length
2067: Dim horizontal As Boolean = (Not DHas(spec, "axis")) OrElse (CStr(spec("axis")) = "width")
2068: Dim index As Integer = DLineIndex(view, horizontal, want / 1000, "min")
            d = sh.Dimensions.AddLength(view.DVLines2d.Item(index))
        End If
2071: Dim got As Double = DDimValue(d)
2072: If kind = "angle" Then
            record("got") = got * 180.0 / Math.PI
            record("unit") = "deg"
        Else
            record("got") = got * 1000
            record("unit") = "mm"
        End If
2079: Dim wantCmp As Double = want
2080: If kind = "angle" Then
            ' between the top edge and the sloped edge of the plate: 135 degrees inside the part (45 as the supplement)
2082: Dim g As Double = CDbl(record("got"))
            record("want") = 135.0
2084: If Math.Abs(g - 135.0) > 0.05 AndAlso Math.Abs(g - 45.0) > 0.05 Then Throw New Exception("angle dimension reads " & CStr(Math.Round(g, 4)) & " degrees, expected 135 (or 45)")
        Else
2086: If Math.Abs(CDbl(record("got")) - want) > 0.01 Then Throw New Exception(kind & " dimension reads " & CStr(Math.Round(CDbl(record("got")), 4)) & " mm, expected " & CStr(want) & "; view edges " & DDump(view))
        End If
2088: Return record
    End Function

    Private Sub DDraftRun(ByVal app As Object, ByVal id As String, ByVal data As Dictionary(Of String, Object), ByVal row As Dictionary(Of String, Object))
2092: Dim notes As New List(Of String)()
2093: Dim models As New Dictionary(Of String, Dictionary(Of String, Object))()
        For Each m As Object In DList(data("models"))
2095: Dim md As Dictionary(Of String, Object) = DDict(m)
            models(CStr(md("name"))) = md
            DBuildModel(app, md)
        Next
2099: Dim dft As Object = Nothing
2100: Dim sheetsData As Object() = DList(data("sheets"))
2101: Dim dftPath As String = Path.Combine(RunFolder, id & ".dft")
2102: Dim pdfPath As String = Path.Combine(RunFolder, id & ".pdf")
2103: Dim files As New List(Of String)()
2104: Dim dimRecords As New List(Of Object)()
2105: Dim viewCounts As New List(Of Object)()
2106: Dim extentBefore As String = ""
        Try
2108: stepName = "Documents.Add draft"
            dft = app.Documents.Add("SolidEdge.DraftDocument", DTemplate())
2110: Dim links As New Dictionary(Of String, Object)()
2111: Dim projection As String = ""
            Try
2113: Dim pv As Integer = CInt(dft.FilePreferences.DVProjectionAngle)
                projection = Convert.ToString([Enum].GetName(ApiType("DrawingViewProjectionAngleConstants"), pv)) & "=" & CStr(pv)
            Catch ex As Exception
                projection = "unknown"
            End Try
            notes.Add("projection angle " & projection)
2119: Dim firstAngle As Boolean = projection.ToLowerInvariant().Contains("first")
2120: Dim number As Integer = 0
            For Each s As Object In sheetsData
                number += 1
2123: Dim sd As Dictionary(Of String, Object) = DDict(s)
2124: stepName = "sheet " & CStr(number)
2125: Dim sh As Object
2126: If number = 1 Then
                    sh = dft.ActiveSheet
                Else
                    sh = dft.Sheets.Add("Sheet" & CStr(number), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value)
                    sh.Activate()
                End If
                sh.SheetSetup.SheetSizeOption = DSheetCode(CStr(sd("size")), CStr(sd("orientation")))
2133: Dim w As Double = CDbl(sh.SheetSetup.SheetWidth), h As Double = CDbl(sh.SheetSetup.SheetHeight)
2134: Dim modelName As String = CStr(sd("model"))
2135: Dim model As Dictionary(Of String, Object) = models(modelName)
2136: Dim modelPath As String = Path.Combine(RunFolder, CStr(model("file")))
2137: If Not links.ContainsKey(modelPath) Then links(modelPath) = dft.ModelLinks.Add(modelPath)
2138: Dim ml As Object = links(modelPath)
2139: Dim isAssembly As Boolean = (CStr(model("kind")) = "assembly")
2140: Dim viewObjs As New List(Of Object)()
2141: Dim baseView As Object = Nothing
2142: Dim baseScale As Double = 1.0
2143: Dim bw As Double = 0, bh As Double = 0
2144: Dim bx As Double = 0, by As Double = h * 0.5
                For Each vv As Object In DList(sd("views"))
2146: Dim v As Dictionary(Of String, Object) = DDict(vv)
2147: Dim t As String = CStr(v("type"))
2148: stepName = "sheet " & CStr(number) & " view " & t
2149: Dim scale As Double = If(DHas(v, "scale"), DScale(v("scale")), baseScale)
2150: Dim dv As Object = Nothing
2151: If t = "base" Then
2152: Dim orient As Integer = 4
2153: If DHas(v, "orientation") Then
2154: Dim o As String = CStr(v("orientation"))
2155: If o = "Top" Then orient = 1
2156: If o = "Front" Then orient = 4
                        ElseIf modelName = "D06a" Then
                            orient = 1
                        End If
                        bx = 0.05 + 0.04
2161: If baseView Is Nothing AndAlso viewObjs.Count = 0 Then
                            bx = If(w > 0.25, w * 0.30, w * 0.38)
                        End If
2164: If isAssembly Then
                            dv = sh.DrawingViews.AddAssemblyView(ml, orient, scale, bx, by, 0, "", False, 0)
                        Else
                            dv = sh.DrawingViews.AddPartView(ml, orient, scale, bx, by, 0)
                        End If
2169: If baseView Is Nothing Then
                            baseView = dv
                            baseScale = scale
                        End If
2173: Dim x0, y0, x1, y1 As Double
                        dv.Range(x0, y0, x1, y1)
                        bw = x1 - x0
                        bh = y1 - y0
                    ElseIf t = "projected" Then
2178: If baseView Is Nothing Then Throw New Exception("a projected view needs a base view")
2179: Dim ratio As Double = scale / baseScale
2180: Dim fold As Integer
2181: Dim px As Double, py As Double
2182: Dim dir As String = If(DHas(v, "direction"), CStr(v("direction")), If(CStr(v("orientation")) = "Top", "vertical", If(CStr(v("orientation")) = "Right", "beside", "iso")))
2183: If dir = "iso" Then
                            dv = sh.DrawingViews.AddPartView(ml, 9, scale, w * 0.75, h * 0.62, 0)
                        Else
2186: Dim wantTop As Boolean = (dir = "vertical")
2187: If wantTop Then
                                fold = If(firstAngle AndAlso DHas(v, "orientation"), 2, 1)
                                px = bx
                                py = by + If(fold = 1, 1, -1) * (bh / 2 + Math.Max(bw, bh) * ratio / 2 + 0.02)
                            Else
                                fold = If(firstAngle AndAlso DHas(v, "orientation"), 4, 3)
                                px = bx + If(fold = 3, 1, -1) * (bw / 2 + Math.Max(bw, bh) * ratio / 2 + 0.02)
                                py = by
                            End If
                            dv = sh.DrawingViews.AddByFold(baseView, fold, px, py)
2197: If Math.Abs(ratio - 1.0) > 0.000001 Then
                                dv.ScaleFactor = scale
                            End If
                        End If
                    ElseIf t = "section" Then
2202: Dim cp As Object = baseView.CuttingPlanes.Add()
2203: Dim bx0, by0 As Double
                        baseView.GetOrigin(bx0, by0)
2205: Dim lx As Double = bx0 + DNum(DDict(v("line"))("x")) / 1000 * baseScale
                        cp.Profile.Lines2d.AddBy2Points(lx, by0 - bh / 2 - 0.01, lx, by0 + bh / 2 + 0.01)
                        cp.Caption = "A"
                        dv = cp.CreateView(0)
                        dv.SetOrigin(bx0 + bw / 2 + 0.04 + bw / 2, by0)
                    ElseIf t = "detail" Then
2211: Dim bx0, by0 As Double
                        baseView.GetOrigin(bx0, by0)
2213: Dim radius As Double = DNum(v("diameter")) / 2000 * baseScale
2214: Dim cx As Double = bx0 + bw / 2, cy As Double = by0 + bh / 2
                        dv = sh.DrawingViews.AddDetailView(baseView, cx, cy, radius, scale, bx0 + bw / 2 + 0.05, by0 + bh / 2 + 0.03, False)
                    Else
2217: Throw New Exception("view type " & t)
                    End If
                    viewObjs.Add(dv)
2220: If DHas(v, "labels") AndAlso CBool(v("labels")) Then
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
2235: stepName = "sheet " & CStr(number) & " dimension"
2236: Dim spec As Dictionary(Of String, Object) = DDict(dd)
2237: Dim target As New List(Of Object)()
2238: If DHas(spec, "view") AndAlso viewObjs.Count > 1 Then target.Add(viewObjs(0))
                    target.Add(viewObjs(If(DHas(spec, "view") AndAlso viewObjs.Count > 1, viewObjs.Count - 1, 0)))
2240: If Not DHas(spec, "view") Then
                        target.Clear()
                        For Each vo As Object In viewObjs
                            target.Add(vo)
                        Next
                    End If
                    dimRecords.Add(DMakeDimension(sh, target, spec, modelName))
                Next
                For Each cc As Object In DList(sd("centerlines"))
2249: stepName = "sheet " & CStr(number) & " centerline"
2250: Dim cview As Object = viewObjs(viewObjs.Count - 1)
                    DMakeHoleCenterline(sh, cview)
                Next
2253: If DHas(sd, "note") Then
2254: stepName = "sheet " & CStr(number) & " note"
2255: Dim note As Dictionary(Of String, Object) = DDict(sd("note"))
2256: Dim x0, y0, x1, y1 As Double
                    baseView.Range(x0, y0, x1, y1)
2258: Dim topIdx As Integer = 0
2259: Dim allLines As List(Of Double()) = DLines(baseView)
                    For i As Integer = 0 To allLines.Count - 1
2261: If Math.Abs(allLines(i)(3) - allLines(i)(1)) < 0.0000001 AndAlso (topIdx = 0 OrElse allLines(i)(1) > allLines(topIdx - 1)(1)) Then topIdx = i + 1
                    Next
2263: If topIdx = 0 Then Throw New Exception("the base view has no horizontal top edge")
2264: Dim tl As Object = baseView.DVLines2d.Item(topIdx)
2265: Dim tx, ty As Double
                    tl.GetStartPoint(tx, ty)
                    ' The note: a rectangle balloon whose text is the note and whose leader ends on the top edge. Measured on Solid Edge 2026:
                    ' Leaders.Add leaves the document unsaveable (TabletPC inking error), the rectangle balloon saves, exports to PDF and reads back.
2269: Dim balloonTypes As Type = ApiType("DimBalloonTypeConstants")
2270: Dim calloutType As Object = [Enum].Parse(balloonTypes, "igDimBalloonRectangle")
                    notes.Add("note drawn as a rectangle balloon with a leader to the top edge")
2272: Dim bal As Object = sh.Balloons.AddByTerminator(tl, (x0 + x1) / 2, ty, 0, True)
                    bal.BalloonType = CInt(calloutType)
                    bal.BalloonText = CStr(note("text"))
                    bal.SetFreeSpacePoint(x1 + 0.03, y1 + 0.02, 0)
                End If
2277: If DHas(sd, "parts_list") Then
2278: stepName = "sheet " & CStr(number) & " parts list"
2279: Dim pls As Object = Nothing
2280: Dim last As String = ""
                    For Each holder As Object In New Object() {dft, sh, baseView}
                        Try
                            pls = holder.PartsLists
2284: If pls IsNot Nothing Then Exit For
                        Catch ex As Exception
                            last = ex.Message
                        End Try
                    Next
2289: If pls Is Nothing Then Throw New Exception("no PartsLists collection on the draft document, sheet or view: " & last)
2290: Dim balloons As Integer = If(DList(sd("balloons")).Length > 0, 1, 0)
2291: Dim pl As Object = pls.Add(baseView, "", balloons, 1)
                    pl.SetOrigin(w - 0.12, h - 0.03)
                    pl.Update()
                End If
            Next
2296: If DHas(data, "edit") Then
2297: stepName = "edit the part and update the drawing"
2298: Dim edit As Dictionary(Of String, Object) = DDict(data("edit"))
2299: Dim v1 As Object = dft.Sheets.Item(1).DrawingViews.Item(1)
2300: Dim a0, b0, a1, b1 As Double
                v1.Range(a0, b0, a1, b1)
                extentBefore = CStr(Math.Round((a1 - a0) * 1000, 3)) & " x " & CStr(Math.Round((b1 - b0) * 1000, 3))
2303: Dim partFile As String = Path.Combine(RunFolder, CStr(DDict(DList(data("models"))(0))("file")))
2304: Dim partDoc As Object = app.Documents.Open(partFile)
                Try
2306: Dim ext As Object = partDoc.Models.Item(1).ExtrudedProtrusions.Item(1)
                    Try
                        ext.Depth = DNum(edit("distance")) / 1000
                    Catch ex As Exception
2310: Dim names As New List(Of String)()
                        For Each mi As System.Reflection.MemberInfo In ApiType("ExtrudedProtrusion").GetMembers()
2312: If System.Text.RegularExpressions.Regex.IsMatch(mi.Name, "Depth|Length|Distance|Extent|Dimension|Offset") Then names.Add(mi.Name)
                        Next
2314: Throw New Exception("ExtrudedProtrusion length not settable (" & ex.Message & "); members: " & String.Join(" ", names.ToArray()))
                    End Try
2316: BlankProperties(partDoc)
                    partDoc.Save()
                    ' The part's STEP copy follows the edit, so it stays the reference for the saved part.
2319: BlankProperties(partDoc)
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
2332: Dim extentAfter As String = CStr(Math.Round((a1 - a0) * 1000, 3)) & " x " & CStr(Math.Round((b1 - b0) * 1000, 3))
                notes.Add("view extent before the part edit " & extentBefore & " mm, after " & extentAfter & " mm")
2334: If extentBefore = extentAfter Then Throw New Exception("the drawing view did not change when its part was edited (" & extentBefore & " mm)")
            End If
            ' title block fields: the recipe's own values; author and company are the fixed builder identity
2337: stepName = "title block"
2338: BlankProperties(dft)
            dft.SummaryInfo.Author = "Fixture Builder"
            dft.SummaryInfo.Company = "Fixture Builder"
2341: Dim tb2 As Object = data("title_block")
2342: If TypeOf tb2 Is Dictionary(Of String, Object) Then
2343: Dim t2 As Dictionary(Of String, Object) = DDict(tb2)
2344: If DHas(t2, "title") Then dft.SummaryInfo.Title = CStr(t2("title"))
2345: If DHas(t2, "part_number") Then dft.SummaryInfo.DocumentNumber = CStr(t2("part_number"))
2346: If DHas(t2, "designer") Then dft.SummaryInfo.Manager = CStr(t2("designer"))
            End If
2348: stepName = "SaveAs draft"
            dft.SaveAs(dftPath)
            files.Add(id & ".dft")
2351: stepName = "SaveAs PDF"
            dft.SaveAs(pdfPath)
            files.Add(id & ".pdf")
2354: If DHas(data, "export") Then
2355: stepName = "export DXF"
                files.AddRange(DExportDxf(dft, id, sheetsData.Length))
            End If
        Finally
2359: If dft IsNot Nothing Then dft.Close(False, System.Reflection.Missing.Value, False)
        End Try
2361: stepName = "draft readback"
2362: Dim problems As List(Of String) = DReadback(app, id, dftPath, data, dimRecords, notes, pdfPath)
2363: Dim pdfInfo As New FileInfo(pdfPath)
2364: If Not pdfInfo.Exists OrElse pdfInfo.Length < 600 Then problems.Add("the exported PDF is empty (" & CStr(If(pdfInfo.Exists, pdfInfo.Length, -1)) & " bytes)")
        row("measured") = New Dictionary(Of String, Object) From {{"sheets", sheetsData.Length}, {"views", viewCounts.ToArray()}, {"dimensions", dimRecords.ToArray()}, {"pdf_bytes", pdfInfo.Length}}
        row("observations") = notes.ToArray()
2367: If problems.Count > 0 Then
            row("status") = "fail"
            row("mismatches") = problems
2370: Throw New Exception(String.Join("; ", problems.ToArray()))
        End If
        For Each m As Object In DList(data("models"))
2373: Dim md As Dictionary(Of String, Object) = DDict(m)
            For Each part As Object In DList(md("parts"))
                files.Add(CStr(DDict(part)("id")) & ".par")
2376: If File.Exists(Path.Combine(RunFolder, CStr(DDict(part)("id")) & ".step")) Then files.Add(CStr(DDict(part)("id")) & ".step")
            Next
2378: If CStr(md("kind")) = "assembly" Then
                files.Add(CStr(md("file")))
2380: If File.Exists(Path.Combine(RunFolder, Path.ChangeExtension(CStr(md("file")), ".step"))) Then files.Add(Path.ChangeExtension(CStr(md("file")), ".step"))
            End If
        Next
        row("files") = files.ToArray()
    End Sub
    Private Function DExportDxf(ByVal dft As Object, ByVal id As String, ByVal sheetCount As Integer) As List(Of String)
2386: Dim made As New List(Of String)()
2387: If sheetCount <= 1 Then
            dft.SaveCopyAs(Path.Combine(RunFolder, id & ".dxf"))
            made.Add(id & ".dxf")
        Else
2391: Dim folder As String = Path.Combine(RunFolder, id & "-dxf")
            Directory.CreateDirectory(folder)
            For n As Integer = 1 To sheetCount
                dft.Sheets.Item(n).Activate()
                dft.SaveCopyAs(Path.Combine(folder, id & "-sheet" & CStr(n) & ".dxf"))
            Next
2397: Dim asm As System.Reflection.Assembly = System.Reflection.Assembly.Load("System.IO.Compression.FileSystem, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b77a5c561934e089")
2398: Dim zipType As Type = asm.GetType("System.IO.Compression.ZipFile")
            zipType.GetMethod("CreateFromDirectory", New Type() {GetType(String), GetType(String)}).Invoke(Nothing, New Object() {folder, Path.Combine(RunFolder, id & ".zip")})
            made.Add(id & ".zip")
        End If
        For Each f As String In made
2403: If New FileInfo(Path.Combine(RunFolder, f)).Length = 0 Then Throw New Exception("export " & f & " is empty")
        Next
2405: Return made
    End Function
    Private Function DReadback(ByVal app As Object, ByVal id As String, ByVal path As String, ByVal data As Dictionary(Of String, Object), ByVal dimRecords As List(Of Object), ByVal notes As List(Of String), ByVal pdfPath As String) As List(Of String)
2408: Dim problems As New List(Of String)()
2409: Dim doc As Object = Nothing
        Try
2411: doc = app.Documents.Open(path)
2412: Dim sheetsData As Object() = DList(data("sheets"))
2413: Dim sheetCount As Integer = CInt(doc.Sheets.Count)
2414: Dim workSheets As New List(Of Object)()
            For i As Integer = 1 To sheetCount
2416: Dim sh As Object = doc.Sheets.Item(i)
2417: If CInt(sh.SectionType) = 0 Then workSheets.Add(sh)
            Next
2419: If workSheets.Count <> sheetsData.Length Then problems.Add("sheets: read back " & CStr(workSheets.Count) & ", expected " & CStr(sheetsData.Length))
2420: Dim dimsTotal As Integer = 0
            For i As Integer = 0 To Math.Min(workSheets.Count, sheetsData.Length) - 1
2422: Dim sh As Object = workSheets(i)
2423: Dim sd As Dictionary(Of String, Object) = DDict(sheetsData(i))
2424: Dim expectViews As Integer = DList(sd("views")).Length
2425: Dim gotViews As Integer = CInt(sh.DrawingViews.Count)
2426: If gotViews <> expectViews Then problems.Add("sheet " & CStr(i + 1) & " views: read back " & CStr(gotViews) & ", expected " & CStr(expectViews))
2427: Dim code As Integer = DSheetCode(CStr(sd("size")), CStr(sd("orientation")))
2428: If CInt(sh.SheetSetup.SheetSizeOption) <> code Then problems.Add("sheet " & CStr(i + 1) & " size code: read back " & CStr(sh.SheetSetup.SheetSizeOption) & ", expected " & CStr(code))
2429: Dim types As New List(Of String)()
                For k As Integer = 1 To gotViews
2431: Dim vw As Object = sh.DrawingViews.Item(k)
2432: Dim cap As String = ""
2433: If CInt(vw.DrawingViewType) = 4 Then
                        Try
                            cap = " caption " & CStr(vw.CaptionDisplayedTextPrimary)
                        Catch ex As Exception
                        End Try
                    End If
                    types.Add(CStr(CInt(vw.DrawingViewType)) & "@" & CStr(Math.Round(CDbl(vw.ScaleFactor), 4)) & cap)
                Next
                notes.Add("sheet " & CStr(i + 1) & " " & CStr(sd("size")) & " " & CStr(sd("orientation")) & " " & CStr(Math.Round(CDbl(sh.SheetSetup.SheetWidth) * 1000, 1)) & "x" & CStr(Math.Round(CDbl(sh.SheetSetup.SheetHeight) * 1000, 1)) & " mm, view type@scale: " & String.Join(", ", types.ToArray()))
2442: Dim expectScales As New List(Of Double)()
2443: Dim baseScale As Double = 1.0
                For Each vv As Object In DList(sd("views"))
2445: Dim v As Dictionary(Of String, Object) = DDict(vv)
2446: If DHas(v, "scale") Then
                        expectScales.Add(DScale(v("scale")))
2448: If CStr(v("type")) = "base" Then baseScale = DScale(v("scale"))
                    ElseIf CStr(v("type")) = "projected" OrElse CStr(v("type")) = "section" Then
                        expectScales.Add(baseScale)
                    End If
                Next
2453: Dim expectCenterlines As Integer = DList(sd("centerlines")).Length
2454: If expectCenterlines > 0 AndAlso CInt(sh.CenterLines.Count) <> expectCenterlines Then problems.Add("sheet " & CStr(i + 1) & " centerlines: read back " & CStr(sh.CenterLines.Count) & ", expected " & CStr(expectCenterlines))
2455: Dim gotDims As Integer = CInt(sh.Dimensions.Count)
                dimsTotal += gotDims
2457: Dim expectDims As Integer = DList(sd("dimensions")).Length
2458: If gotDims <> expectDims Then problems.Add("sheet " & CStr(i + 1) & " dimensions: read back " & CStr(gotDims) & ", expected " & CStr(expectDims))
2459: If DHas(sd, "note") Then
2460: Dim found As Boolean = False
                    For k As Integer = 1 To CInt(sh.Balloons.Count)
2462: If CStr(sh.Balloons.Item(k).BalloonText).Contains(CStr(DDict(sd("note"))("text"))) Then found = True
                    Next
2464: If Not found Then problems.Add("note text " & CStr(DDict(sd("note"))("text")) & " not found on the reopened sheet")
                End If
2466: If DHas(sd, "parts_list") Then
2467: Dim plc As Integer = 0
                    For Each holder As Object In New Object() {doc, sh}
                        Try
                            plc = Math.Max(plc, CInt(holder.PartsLists.Count))
                        Catch ex As Exception
                        End Try
                    Next
2474: If plc < 1 Then problems.Add("parts list missing after reopen")
2475: Dim expectBalloons As Integer = DList(sd("balloons")).Length
2476: If expectBalloons > 0 Then
2477: Dim bc As Integer = CInt(sh.Balloons.Count)
2478: If bc < expectBalloons Then problems.Add("balloons: read back " & CStr(bc) & ", expected " & CStr(expectBalloons))
                    End If
                End If
                ' dimension values as stored
2482: Dim stored As New List(Of String)()
                For k As Integer = 1 To gotDims
2484: Dim dm As Object = sh.Dimensions.Item(k)
                    stored.Add(CStr(Math.Round(CDbl(dm.Value) * 1000, 4)))
                Next
                notes.Add("sheet " & CStr(i + 1) & " dimension values as stored (m x 1000; an angle is in radians x 1000): " & String.Join(", ", stored.ToArray()))
2488: Dim recorded As Integer = 0
                For Each rec As Object In dimRecords
                    recorded += 1
                Next
            Next
2493: Dim tbd As Object = data("title_block")
2494: If TypeOf tbd Is Dictionary(Of String, Object) Then
2495: Dim t2 As Dictionary(Of String, Object) = DDict(tbd)
2496: If DHas(t2, "title") AndAlso CStr(doc.SummaryInfo.Title) <> CStr(t2("title")) Then problems.Add("title: read back " & CStr(doc.SummaryInfo.Title) & ", expected " & CStr(t2("title")))
2497: If DHas(t2, "part_number") AndAlso CStr(doc.SummaryInfo.DocumentNumber) <> CStr(t2("part_number")) Then problems.Add("part number: read back " & CStr(doc.SummaryInfo.DocumentNumber) & ", expected " & CStr(t2("part_number")))
2498: If DHas(t2, "designer") AndAlso CStr(doc.SummaryInfo.Manager) <> CStr(t2("designer")) Then problems.Add("designer: read back " & CStr(doc.SummaryInfo.Manager) & ", expected " & CStr(t2("designer")))
            End If
            notes.Add("author/company read back: " & CStr(doc.SummaryInfo.Author) & " / " & CStr(doc.SummaryInfo.Company))
2501: If DHas(data, "edit") Then
                ' Measured on Solid Edge 2026: a PDF saved from the drawing in the session that updated it after a part edit is 16 bytes;
                ' the same export from the reopened drawing is the full page.
                doc.UpdateAll(True)
2505: doc.SaveAs(pdfPath)
            End If
        Finally
2508: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
        End Try
2510: Return problems
    End Function

    Public Sub Run(ByVal output As String, ByVal payload As String)
2514: Dim app As Object = System.Runtime.InteropServices.Marshal.GetActiveObject("SolidEdge.Application")
2515: Dim oldAlerts As Boolean = CBool(app.DisplayAlerts)
2516: Dim serializer As New JavaScriptSerializer()
        serializer.MaxJsonLength = Integer.MaxValue
2518: Dim rows As New List(Of Object)()
        acceptedMeasurements.Clear()
        Try
            app.DisplayAlerts = False
2522: Dim version As String = CStr(app.Version)
2523: Dim parts As String() = version.Split("."c)
2524: If parts.Length <> 4 Then Throw New Exception("Expected Solid Edge aa.bb.cc.dd version")
2525: Dim build As String = parts(2) & "." & parts(3)
            ' Never reuse, empty or overwrite an existing folder: take the first free build_solidedge-<version>[-n].
2527: Dim stem As String = "build_solidedge-SolidEdge-" & BuilderVersion
2528: Dim attempt As Integer = 1
            Do
                RunFolder = Path.Combine(output, If(attempt = 1, stem, stem & "-" & CStr(attempt)))
2531: If Not Directory.Exists(RunFolder) AndAlso Not File.Exists(RunFolder) AndAlso Not File.Exists(RunFolder & ".zip") Then Exit Do
                attempt += 1
            Loop
            Directory.CreateDirectory(RunFolder)
            RunFolder = Path.GetFullPath(RunFolder)
            LogMessage("Output folder: " & RunFolder)
            For Each design As Object In CType(serializer.DeserializeObject(payload), Object())
2538: Dim id As String = CStr(design("id"))
                currentRecipe=id
2540: Dim row As New Dictionary(Of String, Object) From {{"id", id}, {"app", "SolidEdge"}, {"version", version}, {"build", build}, {"output", System.IO.Path.GetFileName(RunFolder)}, {"status", "not_scripted"}, {"error", CStr(design("why_not"))}, {"files", New String() {}}, {"seconds", 0.0}}
2541: Dim nativeSuffix As String = CStr(design("suffix"))
2542: Dim clock As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
2543: Dim doc As Object = Nothing
                Try
2545: If CBool(design("scripted")) AndAlso design.ContainsKey("draft") Then
                        DDraftRun(app, id, CType(design("draft"), Dictionary(Of String, Object)), row)
                        row("status") = "ok"
                        row("error") = ""
                    ElseIf CBool(design("scripted")) Then
2550: stepName = "Documents.Add"
2551: doc = app.Documents.Add(CStr(design("progid")))
2552: stepName = "ModelingMode"
2553: If CStr(design("suffix")) <> ".asm" Then doc.ModelingMode = 2
2554: stepName = "runtime interop"
                        InitializeInterop(app)
2556: If nativeSuffix=".asm" Then
                            stepName="privacy/initial assembly save"
2558: BlankProperties(doc)
2559: doc.SaveAs(Path.Combine(RunFolder,id & nativeSuffix))
                        End If
2561: BuildDesign(doc, id)
2562: If nativeSuffix=".asm" Then row("measured")=New Dictionary(Of String,Object) From {{"components",CInt(doc.Occurrences.Count)},{"relationships",CInt(doc.Relations3d.Count)},{"joints",jointRecords.ToArray()}}
2563: stepName = "measure/expect"
2564: If nativeSuffix <> ".asm" Then
2565: Dim measured As Dictionary(Of String, Object) = MeasurePart(doc)
2566: If nativeSuffix=".psm" Then MeasureSheet(doc,measured)
                            row("measured") = measured
2568: Dim misses As List(Of String) = CompareExpected(measured, design("expect"))
                            CompareTwin(id,measured,design("expect"),misses)
                            row("mismatches") = misses
2571: If misses.Count > 0 Then
                                row("status") = "fail"
2573: Throw New Exception(String.Join("; ", misses.ToArray()))
                            End If
                        End If
2576: stepName = "privacy/native"
2577: BlankProperties(doc)
2578: stepName = "SaveAs/native"
2579: doc.SaveAs(Path.Combine(RunFolder, id & nativeSuffix))
2580: stepName = "privacy/STEP"
2581: BlankProperties(doc)
2582: stepName = "SaveAs/STEP"
2583: doc.SaveAs(Path.Combine(RunFolder, id & ".step"))
2584: If nativeSuffix <> ".asm" Then CompleteStepBodies(app, doc, id, row)
                        For Each suffix As String In New String() {nativeSuffix, ".step"}
2586: Dim saved As New FileInfo(Path.Combine(RunFolder, id & suffix))
2587: If Not saved.Exists OrElse saved.Length = 0 Then Throw New Exception("Save did not produce " & id & suffix)
                        Next
                        row("status") = "ok"
                        row("error") = ""
                        row("files") = New String() {id & nativeSuffix, id & ".step"}
2592: If nativeSuffix<>".asm" Then acceptedMeasurements(id)=CType(row("measured"),Dictionary(Of String,Object))
                    End If
                Catch ex As Exception
                    LogDispatchFailure(ex, stepName)
2596: Dim location As Integer = Erl()
2597: If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
2598: Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex)
                    File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
2600: If CStr(row("status")) <> "fail" Then row("status") = If(ex.Data.Contains("ExpectationMismatch"),"fail",If(ex.Data.Contains("NotScripted"),"not_scripted","failed"))
2601: If nativeSuffix=".asm" Then row("joints")=jointRecords.ToArray()
                    row("error") = If(ex.Data.Contains("NotScripted"), SafeError(ex), errorText)
                Finally
2604: If doc IsNot Nothing Then
                        Try
2606: stepName = "Close"
2607: doc.Close(False, System.Reflection.Missing.Value, False)
                        Catch ex As Exception
2609: Dim errorText As String = id & ": Close: line " & CStr(Erl()) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = If(CStr(row("error")) = "", errorText, CStr(row("error")) & "; " & errorText)
                        End Try
                    End If
2615: If CStr(row("status")) = "ok" AndAlso nativeSuffix <> ".dft" Then
                        Try
                            Readback(app, id, nativeSuffix, row)
                        Catch ex As Exception
2619: Dim location As Integer = Erl()
2620: If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
2621: Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = errorText
                        End Try
                    End If
2627: If CStr(row("status")) = "failed" OrElse CStr(row("status")) = "fail" OrElse (CStr(row("status")) = "not_scripted" AndAlso CBool(design("scripted"))) Then
                        ' Close first: Windows may lock a partially saved document.
                        For Each suffix As String In New String() {nativeSuffix, ".step", ".pdf", ".dxf", ".zip"}
                            Try
                                File.Delete(Path.Combine(RunFolder, id & suffix))
                            Catch ex As Exception
2633: Dim errorText As String = id & ": cleanup: line " & CStr(Erl()) & ": " & SafeError(ex)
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
2655: Dim arc10, arc6, arc8, axial18, axis12, axis7, axisline11, axisline6, bend18, bend21, bend34, chamfer14, chamfer15, chamfer16, circle10, circle14, circle15, circle16, circle4, circle5, componentmodel12, componentmodel15, componentmodel19, componentmodel22, componentmodel6, componentmodel9, corner13, diagnostic13, diagnostic16, dimension11, dimension12, dimension13, dimension14, dimension15, dimension16, dimension17, dimension18, dimension19, dimension20, dimension21, dimension22, dimension24, dimension25, dimension28, dimension29, dimension5, dimension6, dimension7, dimension8, dimension9, edge10, edge12, edge13, edge14, edge15, edge16, edge23, edge26, edge27, edge28, edge29, edge7, extent13, face10, face12, face13, face14, face15, face16, face17, face19, face20, face21, face22, face23, face7, face9, feature10, feature12, feature14, feature16, feature18, feature19, feature20, feature22, feature24, feature25, feature27, feature31, feature7, feature8, feature9, filename1, filename4, flange14, flange17, ground3, ground6, hem17, hole16, hole19, hole20, hole24, hole26, holedata15, holedata18, holedata19, holedata23, holedata25, line10, line11, line12, line13, line14, line15, line16, line17, line18, line19, line20, line21, line22, line23, line24, line25, line26, line27, line4, line5, line6, line7, line8, line9, mirror20, mirror27, mirror28, mirror33, model, occurrence2, occurrence5, path1, pattern19, pattern22, pattern23, plane1, plane10, plane11, plane12, plane13, plane14, plane15, plane16, plane17, plane18, plane19, plane2, plane20, plane21, plane22, plane24, plane25, plane26, plane27, plane3, plane32, plane4, plane5, point13, point16, point17, point21, point23, profile12, profile13, profile14, profile15, profile16, profile17, profile19, profile20, profile22, profile23, profile3, profile4, profile7, ps11, ps12, ps13, ps14, ps15, ps16, ps18, ps19, ps2, ps21, ps22, ps3, ps6, rebend20, rebend33, reference11, reference14, reference17, reference21, reference24, reference8, relation12, relation25, round13, round14, round15, round16, round17, round30, spline4, surface21, thinwall13, unbend16, validation10, validation12, validation14, validation16, validation17, validation18, validation20, validation21, validation22, validation23, validation24, validation26, validation30, validation5, validation6, validation7, validation8, vertex14, vertex15, volume11, volume12, volume13, volume14, volume15, volume16, volume17, volume18, volume19, volume20, volume21, volume22, volume23, volume24, volume25, volume26, volume27, volume28, volume29, volume31, volume32, volume34, volume35, volume6, volume7, volume8, volume9, width114, width215 As Object
2656: Dim array1, array10, array100, array101, array102, array103, array104, array105, array106, array107, array108, array109, array11, array110, array111, array112, array113, array114, array115, array116, array117, array118, array119, array12, array120, array121, array122, array123, array124, array125, array126, array127, array128, array129, array13, array130, array131, array132, array133, array134, array135, array136, array137, array138, array139, array14, array140, array141, array142, array143, array144, array145, array146, array147, array148, array149, array15, array150, array151, array152, array153, array154, array155, array156, array157, array158, array159, array16, array160, array161, array162, array163, array164, array165, array166, array167, array168, array169, array17, array170, array171, array172, array173, array174, array175, array176, array177, array178, array179, array18, array180, array181, array182, array183, array184, array185, array186, array187, array188, array189, array19, array190, array191, array192, array193, array194, array195, array196, array197, array198, array199, array2, array20, array200, array201, array202, array203, array204, array205, array206, array207, array208, array209, array21, array210, array211, array212, array213, array214, array215, array216, array217, array218, array219, array22, array220, array221, array222, array223, array224, array225, array226, array227, array228, array229, array23, array230, array231, array232, array233, array234, array24, array25, array26, array27, array28, array29, array3, array30, array31, array32, array33, array34, array35, array36, array37, array38, array39, array4, array40, array41, array42, array43, array44, array45, array46, array47, array48, array49, array5, array50, array51, array52, array53, array54, array55, array56, array57, array58, array59, array6, array60, array61, array62, array63, array64, array65, array66, array67, array68, array69, array7, array70, array71, array72, array73, array74, array75, array76, array77, array78, array79, array8, array80, array81, array82, array83, array84, array85, array86, array87, array88, array89, array9, array90, array91, array92, array93, array94, array95, array96, array97, array98, array99 As Array
        Try
        flangeDiagnosticText = ""
        jointRecords.Clear()
        Select Case id
            Case "P01a"
2662: stepName = "helpers.BasePlane"
2663: plane1 = BasePlane(doc, "XY")
2664: stepName = "doc.ProfileSets.Add"
2665: ps2 = doc.ProfileSets.Add()
2666: stepName = "ps2.Profiles.Add"
2667: profile3 = ps2.Profiles.Add(plane1)
2668: stepName = "profile3.Lines2d.AddBy2Points"
2669: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2670: stepName = "profile3.Lines2d.AddBy2Points"
2671: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2672: stepName = "profile3.Lines2d.AddBy2Points"
2673: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2674: stepName = "profile3.Lines2d.AddBy2Points"
2675: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2676: stepName = "profile3.Relations2d.AddKeypoint"
2677: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2678: stepName = "profile3.Relations2d.AddKeypoint"
2679: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2680: stepName = "profile3.Relations2d.AddKeypoint"
2681: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2682: stepName = "profile3.Relations2d.AddKeypoint"
2683: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2684: stepName = "profile3.Relations2d.AddFix"
2685: profile3.Relations2d.AddFix(line4)
2686: stepName = "profile3.Relations2d.AddFix"
2687: profile3.Relations2d.AddFix(line6)
2688: stepName = "profile3.Dimensions.Constraint"
2689: profile3.Dimensions.Constraint = False
2690: stepName = "profile3.Dimensions.AddLength"
2691: dimension8 = profile3.Dimensions.AddLength(line4)
2692: stepName = "profile3.Dimensions.AddLength"
2693: dimension9 = profile3.Dimensions.AddLength(line5)
2694: stepName = "profile3.End"
2695: validation10 = profile3.[End](12)
2696: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2697: stepName = "profile3.Visible"
2698: profile3.Visible = False
2699: stepName = "helpers.BodyVolume"
2700: volume11 = BodyVolume(doc)
2701: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2702: array1 = TypedArray("Profile", New Object() {profile3})
2703: model = doc.Models.AddFiniteExtrudedProtrusion(1, array1, PlaneSide(plane1, 2, 2), 0.01)
2704: stepName = "helpers.CheckFeature"
2705: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2706: stepName = "model.ExtrudedProtrusions.Item"
2707: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P01b"
2709: stepName = "helpers.BasePlane"
2710: plane1 = BasePlane(doc, "XY")
2711: stepName = "doc.ProfileSets.Add"
2712: ps2 = doc.ProfileSets.Add()
2713: stepName = "ps2.Profiles.Add"
2714: profile3 = ps2.Profiles.Add(plane1)
2715: stepName = "profile3.Lines2d.AddBy2Points"
2716: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2717: stepName = "profile3.Lines2d.AddBy2Points"
2718: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2719: stepName = "profile3.Lines2d.AddBy2Points"
2720: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2721: stepName = "profile3.Lines2d.AddBy2Points"
2722: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2723: stepName = "profile3.Relations2d.AddKeypoint"
2724: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2725: stepName = "profile3.Relations2d.AddKeypoint"
2726: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2727: stepName = "profile3.Relations2d.AddKeypoint"
2728: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2729: stepName = "profile3.Relations2d.AddKeypoint"
2730: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2731: stepName = "profile3.Relations2d.AddFix"
2732: profile3.Relations2d.AddFix(line4)
2733: stepName = "profile3.Relations2d.AddFix"
2734: profile3.Relations2d.AddFix(line6)
2735: stepName = "profile3.Dimensions.Constraint"
2736: profile3.Dimensions.Constraint = False
2737: stepName = "profile3.Dimensions.AddLength"
2738: dimension8 = profile3.Dimensions.AddLength(line4)
2739: stepName = "profile3.Dimensions.AddLength"
2740: dimension9 = profile3.Dimensions.AddLength(line5)
2741: stepName = "profile3.End"
2742: validation10 = profile3.[End](12)
2743: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2744: stepName = "profile3.Visible"
2745: profile3.Visible = False
2746: stepName = "helpers.BodyVolume"
2747: volume11 = BodyVolume(doc)
2748: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2749: array2 = TypedArray("Profile", New Object() {profile3})
2750: model = doc.Models.AddFiniteExtrudedProtrusion(1, array2, PlaneSide(plane1, 2, 2), 0.012)
2751: stepName = "helpers.CheckFeature"
2752: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2753: stepName = "model.ExtrudedProtrusions.Item"
2754: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P02a"
2756: stepName = "helpers.BasePlane"
2757: plane1 = BasePlane(doc, "XZ")
2758: stepName = "doc.ProfileSets.Add"
2759: ps2 = doc.ProfileSets.Add()
2760: stepName = "ps2.Profiles.Add"
2761: profile3 = ps2.Profiles.Add(plane1)
2762: stepName = "profile3.Lines2d.AddBy2Points"
2763: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
2764: stepName = "profile3.Lines2d.AddBy2Points"
2765: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
2766: stepName = "profile3.Lines2d.AddBy2Points"
2767: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
2768: stepName = "profile3.Lines2d.AddBy2Points"
2769: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
2770: stepName = "profile3.Relations2d.AddKeypoint"
2771: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2772: stepName = "profile3.Relations2d.AddKeypoint"
2773: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2774: stepName = "profile3.Relations2d.AddKeypoint"
2775: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2776: stepName = "profile3.Relations2d.AddKeypoint"
2777: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2778: stepName = "profile3.Relations2d.AddFix"
2779: profile3.Relations2d.AddFix(line4)
2780: stepName = "profile3.Relations2d.AddFix"
2781: profile3.Relations2d.AddFix(line6)
2782: stepName = "profile3.Dimensions.Constraint"
2783: profile3.Dimensions.Constraint = False
2784: stepName = "profile3.Dimensions.AddLength"
2785: dimension8 = profile3.Dimensions.AddLength(line4)
2786: stepName = "profile3.Dimensions.AddLength"
2787: dimension9 = profile3.Dimensions.AddLength(line5)
2788: stepName = "profile3.End"
2789: validation10 = profile3.[End](12)
2790: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2791: stepName = "profile3.Visible"
2792: profile3.Visible = False
2793: stepName = "profile3.Lines2d.AddBy2Points"
2794: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
2795: stepName = "profile3.SetAxisOfRevolution"
2796: axis12 = profile3.SetAxisOfRevolution(axisline11)
2797: stepName = "helpers.BodyVolume"
2798: volume13 = BodyVolume(doc)
2799: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
2800: array3 = TypedArray("Profile", New Object() {profile3})
2801: model = doc.Models.AddFiniteRevolvedProtrusion(1, array3, axis12, 2, 6.283185307179586)
2802: stepName = "helpers.CheckFeature"
2803: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
2804: stepName = "model.RevolvedProtrusions.Item"
2805: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P02b"
2807: stepName = "helpers.BasePlane"
2808: plane1 = BasePlane(doc, "XZ")
2809: stepName = "doc.ProfileSets.Add"
2810: ps2 = doc.ProfileSets.Add()
2811: stepName = "ps2.Profiles.Add"
2812: profile3 = ps2.Profiles.Add(plane1)
2813: stepName = "profile3.Lines2d.AddBy2Points"
2814: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
2815: stepName = "profile3.Lines2d.AddBy2Points"
2816: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
2817: stepName = "profile3.Lines2d.AddBy2Points"
2818: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
2819: stepName = "profile3.Lines2d.AddBy2Points"
2820: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
2821: stepName = "profile3.Relations2d.AddKeypoint"
2822: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2823: stepName = "profile3.Relations2d.AddKeypoint"
2824: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2825: stepName = "profile3.Relations2d.AddKeypoint"
2826: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2827: stepName = "profile3.Relations2d.AddKeypoint"
2828: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2829: stepName = "profile3.Relations2d.AddFix"
2830: profile3.Relations2d.AddFix(line4)
2831: stepName = "profile3.Relations2d.AddFix"
2832: profile3.Relations2d.AddFix(line6)
2833: stepName = "profile3.Dimensions.Constraint"
2834: profile3.Dimensions.Constraint = False
2835: stepName = "profile3.Dimensions.AddLength"
2836: dimension8 = profile3.Dimensions.AddLength(line4)
2837: stepName = "profile3.Dimensions.AddLength"
2838: dimension9 = profile3.Dimensions.AddLength(line5)
2839: stepName = "profile3.End"
2840: validation10 = profile3.[End](12)
2841: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2842: stepName = "profile3.Visible"
2843: profile3.Visible = False
2844: stepName = "profile3.Lines2d.AddBy2Points"
2845: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
2846: stepName = "profile3.SetAxisOfRevolution"
2847: axis12 = profile3.SetAxisOfRevolution(axisline11)
2848: stepName = "helpers.BodyVolume"
2849: volume13 = BodyVolume(doc)
2850: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
2851: array4 = TypedArray("Profile", New Object() {profile3})
2852: model = doc.Models.AddFiniteRevolvedProtrusion(1, array4, axis12, 2, 4.71238898038469)
2853: stepName = "helpers.CheckFeature"
2854: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
2855: stepName = "model.RevolvedProtrusions.Item"
2856: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P03a"
2858: stepName = "helpers.BasePlane"
2859: plane1 = BasePlane(doc, "XY")
2860: stepName = "doc.ProfileSets.Add"
2861: ps2 = doc.ProfileSets.Add()
2862: stepName = "ps2.Profiles.Add"
2863: profile3 = ps2.Profiles.Add(plane1)
2864: stepName = "profile3.Lines2d.AddBy2Points"
2865: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2866: stepName = "profile3.Lines2d.AddBy2Points"
2867: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2868: stepName = "profile3.Lines2d.AddBy2Points"
2869: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2870: stepName = "profile3.Lines2d.AddBy2Points"
2871: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2872: stepName = "profile3.Relations2d.AddKeypoint"
2873: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2874: stepName = "profile3.Relations2d.AddKeypoint"
2875: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2876: stepName = "profile3.Relations2d.AddKeypoint"
2877: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2878: stepName = "profile3.Relations2d.AddKeypoint"
2879: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2880: stepName = "profile3.Relations2d.AddFix"
2881: profile3.Relations2d.AddFix(line4)
2882: stepName = "profile3.Relations2d.AddFix"
2883: profile3.Relations2d.AddFix(line6)
2884: stepName = "profile3.Dimensions.Constraint"
2885: profile3.Dimensions.Constraint = False
2886: stepName = "profile3.Dimensions.AddLength"
2887: dimension8 = profile3.Dimensions.AddLength(line4)
2888: stepName = "profile3.Dimensions.AddLength"
2889: dimension9 = profile3.Dimensions.AddLength(line5)
2890: stepName = "profile3.End"
2891: validation10 = profile3.[End](12)
2892: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2893: stepName = "profile3.Visible"
2894: profile3.Visible = False
2895: stepName = "helpers.BodyVolume"
2896: volume11 = BodyVolume(doc)
2897: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2898: array5 = TypedArray("Profile", New Object() {profile3})
2899: model = doc.Models.AddFiniteExtrudedProtrusion(1, array5, PlaneSide(plane1, 2, 2), 0.01)
2900: stepName = "helpers.CheckFeature"
2901: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2902: stepName = "model.ExtrudedProtrusions.Item"
2903: feature12 = model.ExtrudedProtrusions.Item(1)
2904: stepName = "helpers.FaceAt"
2905: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
2906: stepName = "doc.RefPlanes.AddParallelByDistance"
2907: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2908: stepName = "doc.ProfileSets.Add"
2909: ps15 = doc.ProfileSets.Add()
2910: stepName = "ps15.Profiles.Add"
2911: profile16 = ps15.Profiles.Add(plane14)
2912: stepName = "profile16.Holes2d.Add"
2913: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
2914: stepName = "profile16.End"
2915: validation18 = profile16.[End](1)
2916: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
2917: stepName = "profile16.Visible"
2918: profile16.Visible = False
2919: stepName = "doc.HoleDataCollection.Add"
2920: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
2921: stepName = "helpers.BodyVolume"
2922: volume21 = BodyVolume(doc)
2923: stepName = "model.Holes.AddThroughAll"
2924: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
2925: stepName = "helpers.CheckFeature"
2926: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P03b"
2928: stepName = "helpers.BasePlane"
2929: plane1 = BasePlane(doc, "XY")
2930: stepName = "doc.ProfileSets.Add"
2931: ps2 = doc.ProfileSets.Add()
2932: stepName = "ps2.Profiles.Add"
2933: profile3 = ps2.Profiles.Add(plane1)
2934: stepName = "profile3.Lines2d.AddBy2Points"
2935: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2936: stepName = "profile3.Lines2d.AddBy2Points"
2937: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2938: stepName = "profile3.Lines2d.AddBy2Points"
2939: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2940: stepName = "profile3.Lines2d.AddBy2Points"
2941: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2942: stepName = "profile3.Relations2d.AddKeypoint"
2943: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2944: stepName = "profile3.Relations2d.AddKeypoint"
2945: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2946: stepName = "profile3.Relations2d.AddKeypoint"
2947: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2948: stepName = "profile3.Relations2d.AddKeypoint"
2949: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2950: stepName = "profile3.Relations2d.AddFix"
2951: profile3.Relations2d.AddFix(line4)
2952: stepName = "profile3.Relations2d.AddFix"
2953: profile3.Relations2d.AddFix(line6)
2954: stepName = "profile3.Dimensions.Constraint"
2955: profile3.Dimensions.Constraint = False
2956: stepName = "profile3.Dimensions.AddLength"
2957: dimension8 = profile3.Dimensions.AddLength(line4)
2958: stepName = "profile3.Dimensions.AddLength"
2959: dimension9 = profile3.Dimensions.AddLength(line5)
2960: stepName = "profile3.End"
2961: validation10 = profile3.[End](12)
2962: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2963: stepName = "profile3.Visible"
2964: profile3.Visible = False
2965: stepName = "helpers.BodyVolume"
2966: volume11 = BodyVolume(doc)
2967: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2968: array6 = TypedArray("Profile", New Object() {profile3})
2969: model = doc.Models.AddFiniteExtrudedProtrusion(1, array6, PlaneSide(plane1, 2, 2), 0.01)
2970: stepName = "helpers.CheckFeature"
2971: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2972: stepName = "model.ExtrudedProtrusions.Item"
2973: feature12 = model.ExtrudedProtrusions.Item(1)
2974: stepName = "helpers.FaceAt"
2975: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
2976: stepName = "doc.RefPlanes.AddParallelByDistance"
2977: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2978: stepName = "doc.ProfileSets.Add"
2979: ps15 = doc.ProfileSets.Add()
2980: stepName = "ps15.Profiles.Add"
2981: profile16 = ps15.Profiles.Add(plane14)
2982: stepName = "profile16.Holes2d.Add"
2983: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
2984: stepName = "profile16.End"
2985: validation18 = profile16.[End](1)
2986: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
2987: stepName = "profile16.Visible"
2988: profile16.Visible = False
2989: stepName = "doc.HoleDataCollection.Add"
2990: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igCounterboreHole"), 0.005, 0.009, 0.003, 0.0, 0.0, 0)
2991: stepName = "helpers.BodyVolume"
2992: volume21 = BodyVolume(doc)
2993: stepName = "model.Holes.AddThroughAll"
2994: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
2995: stepName = "helpers.CheckFeature"
2996: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P04a"
2998: stepName = "helpers.BasePlane"
2999: plane1 = BasePlane(doc, "XY")
3000: stepName = "doc.ProfileSets.Add"
3001: ps2 = doc.ProfileSets.Add()
3002: stepName = "ps2.Profiles.Add"
3003: profile3 = ps2.Profiles.Add(plane1)
3004: stepName = "profile3.Lines2d.AddBy2Points"
3005: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3006: stepName = "profile3.Lines2d.AddBy2Points"
3007: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3008: stepName = "profile3.Lines2d.AddBy2Points"
3009: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3010: stepName = "profile3.Lines2d.AddBy2Points"
3011: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3012: stepName = "profile3.Relations2d.AddKeypoint"
3013: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3014: stepName = "profile3.Relations2d.AddKeypoint"
3015: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3016: stepName = "profile3.Relations2d.AddKeypoint"
3017: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3018: stepName = "profile3.Relations2d.AddKeypoint"
3019: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3020: stepName = "profile3.Relations2d.AddFix"
3021: profile3.Relations2d.AddFix(line4)
3022: stepName = "profile3.Relations2d.AddFix"
3023: profile3.Relations2d.AddFix(line6)
3024: stepName = "profile3.Dimensions.Constraint"
3025: profile3.Dimensions.Constraint = False
3026: stepName = "profile3.Dimensions.AddLength"
3027: dimension8 = profile3.Dimensions.AddLength(line4)
3028: stepName = "profile3.Dimensions.AddLength"
3029: dimension9 = profile3.Dimensions.AddLength(line5)
3030: stepName = "profile3.End"
3031: validation10 = profile3.[End](12)
3032: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3033: stepName = "profile3.Visible"
3034: profile3.Visible = False
3035: stepName = "helpers.BodyVolume"
3036: volume11 = BodyVolume(doc)
3037: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3038: array7 = TypedArray("Profile", New Object() {profile3})
3039: model = doc.Models.AddFiniteExtrudedProtrusion(1, array7, PlaneSide(plane1, 2, 2), 0.01)
3040: stepName = "helpers.CheckFeature"
3041: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3042: stepName = "model.ExtrudedProtrusions.Item"
3043: feature12 = model.ExtrudedProtrusions.Item(1)
3044: stepName = "helpers.EdgeAt"
3045: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3046: stepName = "helpers.BodyVolume"
3047: volume15 = BodyVolume(doc)
3048: stepName = "model.Rounds.Add"
3049: array8 = TypedArray("Edge", New Object() {edge13})
3050: array9 = TypedArray("Double", New Object() {0.002})
3051: round14 = model.Rounds.Add(1, array8, array9)
3052: stepName = "helpers.CheckFeature"
3053: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04b"
3055: stepName = "helpers.BasePlane"
3056: plane1 = BasePlane(doc, "XY")
3057: stepName = "doc.ProfileSets.Add"
3058: ps2 = doc.ProfileSets.Add()
3059: stepName = "ps2.Profiles.Add"
3060: profile3 = ps2.Profiles.Add(plane1)
3061: stepName = "profile3.Lines2d.AddBy2Points"
3062: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3063: stepName = "profile3.Lines2d.AddBy2Points"
3064: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3065: stepName = "profile3.Lines2d.AddBy2Points"
3066: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3067: stepName = "profile3.Lines2d.AddBy2Points"
3068: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3069: stepName = "profile3.Relations2d.AddKeypoint"
3070: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3071: stepName = "profile3.Relations2d.AddKeypoint"
3072: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3073: stepName = "profile3.Relations2d.AddKeypoint"
3074: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3075: stepName = "profile3.Relations2d.AddKeypoint"
3076: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3077: stepName = "profile3.Relations2d.AddFix"
3078: profile3.Relations2d.AddFix(line4)
3079: stepName = "profile3.Relations2d.AddFix"
3080: profile3.Relations2d.AddFix(line6)
3081: stepName = "profile3.Dimensions.Constraint"
3082: profile3.Dimensions.Constraint = False
3083: stepName = "profile3.Dimensions.AddLength"
3084: dimension8 = profile3.Dimensions.AddLength(line4)
3085: stepName = "profile3.Dimensions.AddLength"
3086: dimension9 = profile3.Dimensions.AddLength(line5)
3087: stepName = "profile3.End"
3088: validation10 = profile3.[End](12)
3089: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3090: stepName = "profile3.Visible"
3091: profile3.Visible = False
3092: stepName = "helpers.BodyVolume"
3093: volume11 = BodyVolume(doc)
3094: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3095: array10 = TypedArray("Profile", New Object() {profile3})
3096: model = doc.Models.AddFiniteExtrudedProtrusion(1, array10, PlaneSide(plane1, 2, 2), 0.01)
3097: stepName = "helpers.CheckFeature"
3098: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3099: stepName = "model.ExtrudedProtrusions.Item"
3100: feature12 = model.ExtrudedProtrusions.Item(1)
3101: stepName = "helpers.EdgeAt"
3102: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3103: stepName = "helpers.BodyVolume"
3104: volume15 = BodyVolume(doc)
3105: stepName = "model.Rounds.Add"
3106: array11 = TypedArray("Edge", New Object() {edge13})
3107: array12 = TypedArray("Double", New Object() {0.003})
3108: round14 = model.Rounds.Add(1, array11, array12)
3109: stepName = "helpers.CheckFeature"
3110: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04c"
3112: stepName = "helpers.BasePlane"
3113: plane1 = BasePlane(doc, "XY")
3114: stepName = "doc.ProfileSets.Add"
3115: ps2 = doc.ProfileSets.Add()
3116: stepName = "ps2.Profiles.Add"
3117: profile3 = ps2.Profiles.Add(plane1)
3118: stepName = "profile3.Lines2d.AddBy2Points"
3119: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3120: stepName = "profile3.Lines2d.AddBy2Points"
3121: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3122: stepName = "profile3.Lines2d.AddBy2Points"
3123: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3124: stepName = "profile3.Lines2d.AddBy2Points"
3125: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3126: stepName = "profile3.Relations2d.AddKeypoint"
3127: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3128: stepName = "profile3.Relations2d.AddKeypoint"
3129: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3130: stepName = "profile3.Relations2d.AddKeypoint"
3131: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3132: stepName = "profile3.Relations2d.AddKeypoint"
3133: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3134: stepName = "profile3.Relations2d.AddFix"
3135: profile3.Relations2d.AddFix(line4)
3136: stepName = "profile3.Relations2d.AddFix"
3137: profile3.Relations2d.AddFix(line6)
3138: stepName = "profile3.Dimensions.Constraint"
3139: profile3.Dimensions.Constraint = False
3140: stepName = "profile3.Dimensions.AddLength"
3141: dimension8 = profile3.Dimensions.AddLength(line4)
3142: stepName = "profile3.Dimensions.AddLength"
3143: dimension9 = profile3.Dimensions.AddLength(line5)
3144: stepName = "profile3.End"
3145: validation10 = profile3.[End](12)
3146: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3147: stepName = "profile3.Visible"
3148: profile3.Visible = False
3149: stepName = "helpers.BodyVolume"
3150: volume11 = BodyVolume(doc)
3151: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3152: array13 = TypedArray("Profile", New Object() {profile3})
3153: model = doc.Models.AddFiniteExtrudedProtrusion(1, array13, PlaneSide(plane1, 2, 2), 0.01)
3154: stepName = "helpers.CheckFeature"
3155: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3156: stepName = "model.ExtrudedProtrusions.Item"
3157: feature12 = model.ExtrudedProtrusions.Item(1)
3158: stepName = "helpers.EdgeAt"
3159: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3160: stepName = "helpers.EdgeAt"
3161: edge14 = EdgeAt(model, -0.01, 0.015, 0.005, 2)
3162: stepName = "helpers.BodyVolume"
3163: volume16 = BodyVolume(doc)
3164: stepName = "model.Rounds.Add"
3165: array14 = TypedArray("Edge", New Object() {edge13, edge14})
3166: array15 = TypedArray("Double", New Object() {0.002, 0.002})
3167: round15 = model.Rounds.Add(2, array14, array15)
3168: stepName = "helpers.CheckFeature"
3169: CheckFeature(doc, round15, volume16, "change", "model.Rounds.Add", False)
            Case "P04d"
3171: stepName = "helpers.BasePlane"
3172: plane1 = BasePlane(doc, "XY")
3173: stepName = "doc.ProfileSets.Add"
3174: ps2 = doc.ProfileSets.Add()
3175: stepName = "ps2.Profiles.Add"
3176: profile3 = ps2.Profiles.Add(plane1)
3177: stepName = "profile3.Lines2d.AddBy2Points"
3178: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3179: stepName = "profile3.Lines2d.AddBy2Points"
3180: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3181: stepName = "profile3.Lines2d.AddBy2Points"
3182: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3183: stepName = "profile3.Lines2d.AddBy2Points"
3184: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3185: stepName = "profile3.Relations2d.AddKeypoint"
3186: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3187: stepName = "profile3.Relations2d.AddKeypoint"
3188: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3189: stepName = "profile3.Relations2d.AddKeypoint"
3190: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3191: stepName = "profile3.Relations2d.AddKeypoint"
3192: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3193: stepName = "profile3.Relations2d.AddFix"
3194: profile3.Relations2d.AddFix(line4)
3195: stepName = "profile3.Relations2d.AddFix"
3196: profile3.Relations2d.AddFix(line6)
3197: stepName = "profile3.Dimensions.Constraint"
3198: profile3.Dimensions.Constraint = False
3199: stepName = "profile3.Dimensions.AddLength"
3200: dimension8 = profile3.Dimensions.AddLength(line4)
3201: stepName = "profile3.Dimensions.AddLength"
3202: dimension9 = profile3.Dimensions.AddLength(line5)
3203: stepName = "profile3.End"
3204: validation10 = profile3.[End](12)
3205: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3206: stepName = "profile3.Visible"
3207: profile3.Visible = False
3208: stepName = "helpers.BodyVolume"
3209: volume11 = BodyVolume(doc)
3210: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3211: array16 = TypedArray("Profile", New Object() {profile3})
3212: model = doc.Models.AddFiniteExtrudedProtrusion(1, array16, PlaneSide(plane1, 2, 2), 0.01)
3213: stepName = "helpers.CheckFeature"
3214: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3215: stepName = "model.ExtrudedProtrusions.Item"
3216: feature12 = model.ExtrudedProtrusions.Item(1)
3217: stepName = "helpers.EdgeAt"
3218: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3219: stepName = "helpers.VertexAt"
3220: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
3221: stepName = "helpers.VertexAt"
3222: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
3223: stepName = "helpers.BodyVolume"
3224: volume17 = BodyVolume(doc)
3225: stepName = "model.Rounds.AddVariable"
3226: array17 = TypedArray("Edge", New Object() {edge13})
3227: array18 = TypedArray("Vertex", New Object() {vertex14, vertex15})
3228: array19 = TypedArray("Double", New Object() {0.001, 0.003})
3229: round16 = model.Rounds.AddVariable(1, array17, 2, array18, array19)
3230: stepName = "helpers.CheckFeature"
3231: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P04e"
3233: stepName = "helpers.BasePlane"
3234: plane1 = BasePlane(doc, "XY")
3235: stepName = "doc.ProfileSets.Add"
3236: ps2 = doc.ProfileSets.Add()
3237: stepName = "ps2.Profiles.Add"
3238: profile3 = ps2.Profiles.Add(plane1)
3239: stepName = "profile3.Lines2d.AddBy2Points"
3240: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3241: stepName = "profile3.Lines2d.AddBy2Points"
3242: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3243: stepName = "profile3.Lines2d.AddBy2Points"
3244: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3245: stepName = "profile3.Lines2d.AddBy2Points"
3246: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3247: stepName = "profile3.Relations2d.AddKeypoint"
3248: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3249: stepName = "profile3.Relations2d.AddKeypoint"
3250: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3251: stepName = "profile3.Relations2d.AddKeypoint"
3252: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3253: stepName = "profile3.Relations2d.AddKeypoint"
3254: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3255: stepName = "profile3.Relations2d.AddFix"
3256: profile3.Relations2d.AddFix(line4)
3257: stepName = "profile3.Relations2d.AddFix"
3258: profile3.Relations2d.AddFix(line6)
3259: stepName = "profile3.Dimensions.Constraint"
3260: profile3.Dimensions.Constraint = False
3261: stepName = "profile3.Dimensions.AddLength"
3262: dimension8 = profile3.Dimensions.AddLength(line4)
3263: stepName = "profile3.Dimensions.AddLength"
3264: dimension9 = profile3.Dimensions.AddLength(line5)
3265: stepName = "profile3.End"
3266: validation10 = profile3.[End](12)
3267: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3268: stepName = "profile3.Visible"
3269: profile3.Visible = False
3270: stepName = "helpers.BodyVolume"
3271: volume11 = BodyVolume(doc)
3272: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3273: array20 = TypedArray("Profile", New Object() {profile3})
3274: model = doc.Models.AddFiniteExtrudedProtrusion(1, array20, PlaneSide(plane1, 2, 2), 0.01)
3275: stepName = "helpers.CheckFeature"
3276: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3277: stepName = "model.ExtrudedProtrusions.Item"
3278: feature12 = model.ExtrudedProtrusions.Item(1)
3279: stepName = "helpers.EdgeAt"
3280: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3281: stepName = "helpers.VertexAt"
3282: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
3283: stepName = "helpers.VertexAt"
3284: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
3285: stepName = "helpers.BodyVolume"
3286: volume17 = BodyVolume(doc)
3287: stepName = "model.Rounds.AddVariable"
3288: array21 = TypedArray("Edge", New Object() {edge13})
3289: array22 = TypedArray("Vertex", New Object() {vertex14, vertex15})
3290: array23 = TypedArray("Double", New Object() {0.003, 0.001})
3291: round16 = model.Rounds.AddVariable(1, array21, 2, array22, array23)
3292: stepName = "helpers.CheckFeature"
3293: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P05a"
3295: stepName = "helpers.BasePlane"
3296: plane1 = BasePlane(doc, "XY")
3297: stepName = "doc.ProfileSets.Add"
3298: ps2 = doc.ProfileSets.Add()
3299: stepName = "ps2.Profiles.Add"
3300: profile3 = ps2.Profiles.Add(plane1)
3301: stepName = "profile3.Lines2d.AddBy2Points"
3302: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3303: stepName = "profile3.Lines2d.AddBy2Points"
3304: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3305: stepName = "profile3.Lines2d.AddBy2Points"
3306: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3307: stepName = "profile3.Lines2d.AddBy2Points"
3308: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3309: stepName = "profile3.Relations2d.AddKeypoint"
3310: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3311: stepName = "profile3.Relations2d.AddKeypoint"
3312: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3313: stepName = "profile3.Relations2d.AddKeypoint"
3314: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3315: stepName = "profile3.Relations2d.AddKeypoint"
3316: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3317: stepName = "profile3.Relations2d.AddFix"
3318: profile3.Relations2d.AddFix(line4)
3319: stepName = "profile3.Relations2d.AddFix"
3320: profile3.Relations2d.AddFix(line6)
3321: stepName = "profile3.Dimensions.Constraint"
3322: profile3.Dimensions.Constraint = False
3323: stepName = "profile3.Dimensions.AddLength"
3324: dimension8 = profile3.Dimensions.AddLength(line4)
3325: stepName = "profile3.Dimensions.AddLength"
3326: dimension9 = profile3.Dimensions.AddLength(line5)
3327: stepName = "profile3.End"
3328: validation10 = profile3.[End](12)
3329: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3330: stepName = "profile3.Visible"
3331: profile3.Visible = False
3332: stepName = "helpers.BodyVolume"
3333: volume11 = BodyVolume(doc)
3334: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3335: array24 = TypedArray("Profile", New Object() {profile3})
3336: model = doc.Models.AddFiniteExtrudedProtrusion(1, array24, PlaneSide(plane1, 2, 2), 0.01)
3337: stepName = "helpers.CheckFeature"
3338: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3339: stepName = "model.ExtrudedProtrusions.Item"
3340: feature12 = model.ExtrudedProtrusions.Item(1)
3341: stepName = "helpers.EdgeAt"
3342: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
3343: stepName = "helpers.BodyVolume"
3344: volume15 = BodyVolume(doc)
3345: stepName = "model.Chamfers.AddEqualSetback"
3346: array25 = TypedArray("Edge", New Object() {edge13})
3347: chamfer14 = model.Chamfers.AddEqualSetback(1, array25, 0.001)
3348: stepName = "helpers.CheckFeature"
3349: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05b"
3351: stepName = "helpers.BasePlane"
3352: plane1 = BasePlane(doc, "XY")
3353: stepName = "doc.ProfileSets.Add"
3354: ps2 = doc.ProfileSets.Add()
3355: stepName = "ps2.Profiles.Add"
3356: profile3 = ps2.Profiles.Add(plane1)
3357: stepName = "profile3.Lines2d.AddBy2Points"
3358: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3359: stepName = "profile3.Lines2d.AddBy2Points"
3360: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3361: stepName = "profile3.Lines2d.AddBy2Points"
3362: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3363: stepName = "profile3.Lines2d.AddBy2Points"
3364: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3365: stepName = "profile3.Relations2d.AddKeypoint"
3366: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3367: stepName = "profile3.Relations2d.AddKeypoint"
3368: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3369: stepName = "profile3.Relations2d.AddKeypoint"
3370: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3371: stepName = "profile3.Relations2d.AddKeypoint"
3372: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3373: stepName = "profile3.Relations2d.AddFix"
3374: profile3.Relations2d.AddFix(line4)
3375: stepName = "profile3.Relations2d.AddFix"
3376: profile3.Relations2d.AddFix(line6)
3377: stepName = "profile3.Dimensions.Constraint"
3378: profile3.Dimensions.Constraint = False
3379: stepName = "profile3.Dimensions.AddLength"
3380: dimension8 = profile3.Dimensions.AddLength(line4)
3381: stepName = "profile3.Dimensions.AddLength"
3382: dimension9 = profile3.Dimensions.AddLength(line5)
3383: stepName = "profile3.End"
3384: validation10 = profile3.[End](12)
3385: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3386: stepName = "profile3.Visible"
3387: profile3.Visible = False
3388: stepName = "helpers.BodyVolume"
3389: volume11 = BodyVolume(doc)
3390: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3391: array26 = TypedArray("Profile", New Object() {profile3})
3392: model = doc.Models.AddFiniteExtrudedProtrusion(1, array26, PlaneSide(plane1, 2, 2), 0.01)
3393: stepName = "helpers.CheckFeature"
3394: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3395: stepName = "model.ExtrudedProtrusions.Item"
3396: feature12 = model.ExtrudedProtrusions.Item(1)
3397: stepName = "helpers.EdgeAt"
3398: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
3399: stepName = "helpers.BodyVolume"
3400: volume15 = BodyVolume(doc)
3401: stepName = "model.Chamfers.AddEqualSetback"
3402: array27 = TypedArray("Edge", New Object() {edge13})
3403: chamfer14 = model.Chamfers.AddEqualSetback(1, array27, 0.0015)
3404: stepName = "helpers.CheckFeature"
3405: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05c"
3407: stepName = "helpers.BasePlane"
3408: plane1 = BasePlane(doc, "XY")
3409: stepName = "doc.ProfileSets.Add"
3410: ps2 = doc.ProfileSets.Add()
3411: stepName = "ps2.Profiles.Add"
3412: profile3 = ps2.Profiles.Add(plane1)
3413: stepName = "profile3.Lines2d.AddBy2Points"
3414: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3415: stepName = "profile3.Lines2d.AddBy2Points"
3416: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3417: stepName = "profile3.Lines2d.AddBy2Points"
3418: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3419: stepName = "profile3.Lines2d.AddBy2Points"
3420: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3421: stepName = "profile3.Relations2d.AddKeypoint"
3422: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3423: stepName = "profile3.Relations2d.AddKeypoint"
3424: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3425: stepName = "profile3.Relations2d.AddKeypoint"
3426: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3427: stepName = "profile3.Relations2d.AddKeypoint"
3428: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3429: stepName = "profile3.Relations2d.AddFix"
3430: profile3.Relations2d.AddFix(line4)
3431: stepName = "profile3.Relations2d.AddFix"
3432: profile3.Relations2d.AddFix(line6)
3433: stepName = "profile3.Dimensions.Constraint"
3434: profile3.Dimensions.Constraint = False
3435: stepName = "profile3.Dimensions.AddLength"
3436: dimension8 = profile3.Dimensions.AddLength(line4)
3437: stepName = "profile3.Dimensions.AddLength"
3438: dimension9 = profile3.Dimensions.AddLength(line5)
3439: stepName = "profile3.End"
3440: validation10 = profile3.[End](12)
3441: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3442: stepName = "profile3.Visible"
3443: profile3.Visible = False
3444: stepName = "helpers.BodyVolume"
3445: volume11 = BodyVolume(doc)
3446: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3447: array28 = TypedArray("Profile", New Object() {profile3})
3448: model = doc.Models.AddFiniteExtrudedProtrusion(1, array28, PlaneSide(plane1, 2, 2), 0.01)
3449: stepName = "helpers.CheckFeature"
3450: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3451: stepName = "model.ExtrudedProtrusions.Item"
3452: feature12 = model.ExtrudedProtrusions.Item(1)
3453: stepName = "helpers.EdgeAt"
3454: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
3455: stepName = "helpers.ChamferFace"
3456: face14 = ChamferFace(model, edge13, False)
3457: stepName = "helpers.BodyVolume"
3458: volume16 = BodyVolume(doc)
3459: stepName = "model.Chamfers.AddUnequalSetback"
3460: array29 = TypedArray("Edge", New Object() {edge13})
3461: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array29, 0.001, 0.002)
3462: stepName = "helpers.CheckFeature"
3463: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05d"
3465: stepName = "helpers.BasePlane"
3466: plane1 = BasePlane(doc, "XY")
3467: stepName = "doc.ProfileSets.Add"
3468: ps2 = doc.ProfileSets.Add()
3469: stepName = "ps2.Profiles.Add"
3470: profile3 = ps2.Profiles.Add(plane1)
3471: stepName = "profile3.Lines2d.AddBy2Points"
3472: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3473: stepName = "profile3.Lines2d.AddBy2Points"
3474: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3475: stepName = "profile3.Lines2d.AddBy2Points"
3476: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3477: stepName = "profile3.Lines2d.AddBy2Points"
3478: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3479: stepName = "profile3.Relations2d.AddKeypoint"
3480: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3481: stepName = "profile3.Relations2d.AddKeypoint"
3482: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3483: stepName = "profile3.Relations2d.AddKeypoint"
3484: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3485: stepName = "profile3.Relations2d.AddKeypoint"
3486: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3487: stepName = "profile3.Relations2d.AddFix"
3488: profile3.Relations2d.AddFix(line4)
3489: stepName = "profile3.Relations2d.AddFix"
3490: profile3.Relations2d.AddFix(line6)
3491: stepName = "profile3.Dimensions.Constraint"
3492: profile3.Dimensions.Constraint = False
3493: stepName = "profile3.Dimensions.AddLength"
3494: dimension8 = profile3.Dimensions.AddLength(line4)
3495: stepName = "profile3.Dimensions.AddLength"
3496: dimension9 = profile3.Dimensions.AddLength(line5)
3497: stepName = "profile3.End"
3498: validation10 = profile3.[End](12)
3499: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3500: stepName = "profile3.Visible"
3501: profile3.Visible = False
3502: stepName = "helpers.BodyVolume"
3503: volume11 = BodyVolume(doc)
3504: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3505: array30 = TypedArray("Profile", New Object() {profile3})
3506: model = doc.Models.AddFiniteExtrudedProtrusion(1, array30, PlaneSide(plane1, 2, 2), 0.01)
3507: stepName = "helpers.CheckFeature"
3508: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3509: stepName = "model.ExtrudedProtrusions.Item"
3510: feature12 = model.ExtrudedProtrusions.Item(1)
3511: stepName = "helpers.EdgeAt"
3512: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
3513: stepName = "helpers.ChamferFace"
3514: face14 = ChamferFace(model, edge13, True)
3515: stepName = "helpers.BodyVolume"
3516: volume16 = BodyVolume(doc)
3517: stepName = "model.Chamfers.AddUnequalSetback"
3518: array31 = TypedArray("Edge", New Object() {edge13})
3519: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array31, 0.001, 0.002)
3520: stepName = "helpers.CheckFeature"
3521: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05e"
3523: stepName = "helpers.BasePlane"
3524: plane1 = BasePlane(doc, "XY")
3525: stepName = "doc.ProfileSets.Add"
3526: ps2 = doc.ProfileSets.Add()
3527: stepName = "ps2.Profiles.Add"
3528: profile3 = ps2.Profiles.Add(plane1)
3529: stepName = "profile3.Lines2d.AddBy2Points"
3530: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3531: stepName = "profile3.Lines2d.AddBy2Points"
3532: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3533: stepName = "profile3.Lines2d.AddBy2Points"
3534: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3535: stepName = "profile3.Lines2d.AddBy2Points"
3536: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3537: stepName = "profile3.Relations2d.AddKeypoint"
3538: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3539: stepName = "profile3.Relations2d.AddKeypoint"
3540: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3541: stepName = "profile3.Relations2d.AddKeypoint"
3542: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3543: stepName = "profile3.Relations2d.AddKeypoint"
3544: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3545: stepName = "profile3.Relations2d.AddFix"
3546: profile3.Relations2d.AddFix(line4)
3547: stepName = "profile3.Relations2d.AddFix"
3548: profile3.Relations2d.AddFix(line6)
3549: stepName = "profile3.Dimensions.Constraint"
3550: profile3.Dimensions.Constraint = False
3551: stepName = "profile3.Dimensions.AddLength"
3552: dimension8 = profile3.Dimensions.AddLength(line4)
3553: stepName = "profile3.Dimensions.AddLength"
3554: dimension9 = profile3.Dimensions.AddLength(line5)
3555: stepName = "profile3.End"
3556: validation10 = profile3.[End](12)
3557: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3558: stepName = "profile3.Visible"
3559: profile3.Visible = False
3560: stepName = "helpers.BodyVolume"
3561: volume11 = BodyVolume(doc)
3562: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3563: array32 = TypedArray("Profile", New Object() {profile3})
3564: model = doc.Models.AddFiniteExtrudedProtrusion(1, array32, PlaneSide(plane1, 2, 2), 0.01)
3565: stepName = "helpers.CheckFeature"
3566: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3567: stepName = "model.ExtrudedProtrusions.Item"
3568: feature12 = model.ExtrudedProtrusions.Item(1)
3569: stepName = "helpers.EdgeAt"
3570: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
3571: stepName = "helpers.FaceAt"
3572: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
3573: stepName = "helpers.BodyVolume"
3574: volume16 = BodyVolume(doc)
3575: stepName = "model.Chamfers.AddSetbackAngle"
3576: array33 = TypedArray("Edge", New Object() {edge13})
3577: chamfer15 = model.Chamfers.AddSetbackAngle(face14, 1, array33, 0.002, 0.5235987755982988)
3578: stepName = "helpers.CheckFeature"
3579: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P05f"
3581: stepName = "helpers.BasePlane"
3582: plane1 = BasePlane(doc, "XY")
3583: stepName = "doc.ProfileSets.Add"
3584: ps2 = doc.ProfileSets.Add()
3585: stepName = "ps2.Profiles.Add"
3586: profile3 = ps2.Profiles.Add(plane1)
3587: stepName = "profile3.Lines2d.AddBy2Points"
3588: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3589: stepName = "profile3.Lines2d.AddBy2Points"
3590: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3591: stepName = "profile3.Lines2d.AddBy2Points"
3592: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3593: stepName = "profile3.Lines2d.AddBy2Points"
3594: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3595: stepName = "profile3.Relations2d.AddKeypoint"
3596: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3597: stepName = "profile3.Relations2d.AddKeypoint"
3598: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3599: stepName = "profile3.Relations2d.AddKeypoint"
3600: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3601: stepName = "profile3.Relations2d.AddKeypoint"
3602: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3603: stepName = "profile3.Relations2d.AddFix"
3604: profile3.Relations2d.AddFix(line4)
3605: stepName = "profile3.Relations2d.AddFix"
3606: profile3.Relations2d.AddFix(line6)
3607: stepName = "profile3.Dimensions.Constraint"
3608: profile3.Dimensions.Constraint = False
3609: stepName = "profile3.Dimensions.AddLength"
3610: dimension8 = profile3.Dimensions.AddLength(line4)
3611: stepName = "profile3.Dimensions.AddLength"
3612: dimension9 = profile3.Dimensions.AddLength(line5)
3613: stepName = "profile3.End"
3614: validation10 = profile3.[End](12)
3615: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3616: stepName = "profile3.Visible"
3617: profile3.Visible = False
3618: stepName = "helpers.BodyVolume"
3619: volume11 = BodyVolume(doc)
3620: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3621: array34 = TypedArray("Profile", New Object() {profile3})
3622: model = doc.Models.AddFiniteExtrudedProtrusion(1, array34, PlaneSide(plane1, 2, 2), 0.01)
3623: stepName = "helpers.CheckFeature"
3624: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3625: stepName = "model.ExtrudedProtrusions.Item"
3626: feature12 = model.ExtrudedProtrusions.Item(1)
3627: stepName = "helpers.EdgeAt"
3628: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
3629: stepName = "helpers.FaceAt"
3630: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
3631: stepName = "helpers.OtherFace"
3632: face15 = OtherFace(model, edge13, face14)
3633: stepName = "helpers.BodyVolume"
3634: volume17 = BodyVolume(doc)
3635: stepName = "model.Chamfers.AddSetbackAngle"
3636: array35 = TypedArray("Edge", New Object() {edge13})
3637: chamfer16 = model.Chamfers.AddSetbackAngle(face15, 1, array35, 0.002, 0.5235987755982988)
3638: stepName = "helpers.CheckFeature"
3639: CheckFeature(doc, chamfer16, volume17, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P06a"
3641: stepName = "helpers.BasePlane"
3642: plane1 = BasePlane(doc, "XY")
3643: stepName = "doc.ProfileSets.Add"
3644: ps2 = doc.ProfileSets.Add()
3645: stepName = "ps2.Profiles.Add"
3646: profile3 = ps2.Profiles.Add(plane1)
3647: stepName = "profile3.Lines2d.AddBy2Points"
3648: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3649: stepName = "profile3.Lines2d.AddBy2Points"
3650: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3651: stepName = "profile3.Lines2d.AddBy2Points"
3652: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3653: stepName = "profile3.Lines2d.AddBy2Points"
3654: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3655: stepName = "profile3.Relations2d.AddKeypoint"
3656: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3657: stepName = "profile3.Relations2d.AddKeypoint"
3658: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3659: stepName = "profile3.Relations2d.AddKeypoint"
3660: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3661: stepName = "profile3.Relations2d.AddKeypoint"
3662: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3663: stepName = "profile3.Relations2d.AddFix"
3664: profile3.Relations2d.AddFix(line4)
3665: stepName = "profile3.Relations2d.AddFix"
3666: profile3.Relations2d.AddFix(line6)
3667: stepName = "profile3.Dimensions.Constraint"
3668: profile3.Dimensions.Constraint = False
3669: stepName = "profile3.Dimensions.AddLength"
3670: dimension8 = profile3.Dimensions.AddLength(line4)
3671: stepName = "profile3.Dimensions.AddLength"
3672: dimension9 = profile3.Dimensions.AddLength(line5)
3673: stepName = "profile3.End"
3674: validation10 = profile3.[End](12)
3675: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3676: stepName = "profile3.Visible"
3677: profile3.Visible = False
3678: stepName = "helpers.BodyVolume"
3679: volume11 = BodyVolume(doc)
3680: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3681: array36 = TypedArray("Profile", New Object() {profile3})
3682: model = doc.Models.AddFiniteExtrudedProtrusion(1, array36, PlaneSide(plane1, 2, 2), 0.01)
3683: stepName = "helpers.CheckFeature"
3684: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3685: stepName = "model.ExtrudedProtrusions.Item"
3686: feature12 = model.ExtrudedProtrusions.Item(1)
3687: stepName = "helpers.FaceAt"
3688: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
3689: stepName = "helpers.BodyVolume"
3690: volume15 = BodyVolume(doc)
3691: stepName = "model.Thinwalls.Add"
3692: array37 = TypedArray("Face", New Object() {face14})
3693: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.0015, array37)
3694: stepName = "helpers.CheckFeature"
3695: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P06b"
3697: stepName = "helpers.BasePlane"
3698: plane1 = BasePlane(doc, "XY")
3699: stepName = "doc.ProfileSets.Add"
3700: ps2 = doc.ProfileSets.Add()
3701: stepName = "ps2.Profiles.Add"
3702: profile3 = ps2.Profiles.Add(plane1)
3703: stepName = "profile3.Lines2d.AddBy2Points"
3704: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3705: stepName = "profile3.Lines2d.AddBy2Points"
3706: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3707: stepName = "profile3.Lines2d.AddBy2Points"
3708: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3709: stepName = "profile3.Lines2d.AddBy2Points"
3710: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3711: stepName = "profile3.Relations2d.AddKeypoint"
3712: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3713: stepName = "profile3.Relations2d.AddKeypoint"
3714: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3715: stepName = "profile3.Relations2d.AddKeypoint"
3716: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3717: stepName = "profile3.Relations2d.AddKeypoint"
3718: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3719: stepName = "profile3.Relations2d.AddFix"
3720: profile3.Relations2d.AddFix(line4)
3721: stepName = "profile3.Relations2d.AddFix"
3722: profile3.Relations2d.AddFix(line6)
3723: stepName = "profile3.Dimensions.Constraint"
3724: profile3.Dimensions.Constraint = False
3725: stepName = "profile3.Dimensions.AddLength"
3726: dimension8 = profile3.Dimensions.AddLength(line4)
3727: stepName = "profile3.Dimensions.AddLength"
3728: dimension9 = profile3.Dimensions.AddLength(line5)
3729: stepName = "profile3.End"
3730: validation10 = profile3.[End](12)
3731: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3732: stepName = "profile3.Visible"
3733: profile3.Visible = False
3734: stepName = "helpers.BodyVolume"
3735: volume11 = BodyVolume(doc)
3736: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3737: array38 = TypedArray("Profile", New Object() {profile3})
3738: model = doc.Models.AddFiniteExtrudedProtrusion(1, array38, PlaneSide(plane1, 2, 2), 0.01)
3739: stepName = "helpers.CheckFeature"
3740: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3741: stepName = "model.ExtrudedProtrusions.Item"
3742: feature12 = model.ExtrudedProtrusions.Item(1)
3743: stepName = "helpers.FaceAt"
3744: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
3745: stepName = "helpers.BodyVolume"
3746: volume15 = BodyVolume(doc)
3747: stepName = "model.Thinwalls.Add"
3748: array39 = TypedArray("Face", New Object() {face14})
3749: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.002, array39)
3750: stepName = "helpers.CheckFeature"
3751: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P07a"
3753: stepName = "helpers.BasePlane"
3754: plane1 = BasePlane(doc, "XY")
3755: stepName = "doc.ProfileSets.Add"
3756: ps2 = doc.ProfileSets.Add()
3757: stepName = "ps2.Profiles.Add"
3758: profile3 = ps2.Profiles.Add(plane1)
3759: stepName = "profile3.Lines2d.AddBy2Points"
3760: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
3761: stepName = "profile3.Lines2d.AddBy2Points"
3762: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
3763: stepName = "profile3.Lines2d.AddBy2Points"
3764: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
3765: stepName = "profile3.Lines2d.AddBy2Points"
3766: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3767: stepName = "profile3.Relations2d.AddKeypoint"
3768: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3769: stepName = "profile3.Relations2d.AddKeypoint"
3770: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3771: stepName = "profile3.Relations2d.AddKeypoint"
3772: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3773: stepName = "profile3.Relations2d.AddKeypoint"
3774: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3775: stepName = "profile3.Relations2d.AddFix"
3776: profile3.Relations2d.AddFix(line4)
3777: stepName = "profile3.Relations2d.AddFix"
3778: profile3.Relations2d.AddFix(line6)
3779: stepName = "profile3.Dimensions.Constraint"
3780: profile3.Dimensions.Constraint = False
3781: stepName = "profile3.Dimensions.AddLength"
3782: dimension8 = profile3.Dimensions.AddLength(line4)
3783: stepName = "profile3.Dimensions.AddLength"
3784: dimension9 = profile3.Dimensions.AddLength(line5)
3785: stepName = "profile3.End"
3786: validation10 = profile3.[End](12)
3787: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3788: stepName = "profile3.Visible"
3789: profile3.Visible = False
3790: stepName = "helpers.BodyVolume"
3791: volume11 = BodyVolume(doc)
3792: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3793: array40 = TypedArray("Profile", New Object() {profile3})
3794: model = doc.Models.AddFiniteExtrudedProtrusion(1, array40, PlaneSide(plane1, 2, 2), 0.005)
3795: stepName = "helpers.CheckFeature"
3796: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3797: stepName = "model.ExtrudedProtrusions.Item"
3798: feature12 = model.ExtrudedProtrusions.Item(1)
3799: stepName = "helpers.FaceAt"
3800: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
3801: stepName = "doc.RefPlanes.AddParallelByDistance"
3802: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3803: stepName = "doc.ProfileSets.Add"
3804: ps15 = doc.ProfileSets.Add()
3805: stepName = "ps15.Profiles.Add"
3806: profile16 = ps15.Profiles.Add(plane14)
3807: stepName = "profile16.Holes2d.Add"
3808: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
3809: stepName = "profile16.End"
3810: validation18 = profile16.[End](1)
3811: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
3812: stepName = "profile16.Visible"
3813: profile16.Visible = False
3814: stepName = "doc.HoleDataCollection.Add"
3815: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
3816: stepName = "helpers.BodyVolume"
3817: volume21 = BodyVolume(doc)
3818: stepName = "model.Holes.AddThroughAll"
3819: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
3820: stepName = "helpers.CheckFeature"
3821: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
3822: stepName = "helpers.BasePlane"
3823: plane22 = BasePlane(doc, "XY")
3824: stepName = "helpers.BodyVolume"
3825: volume24 = BodyVolume(doc)
3826: stepName = "model.Patterns.AddByRectangular"
3827: array41 = TypedArray("Hole", New Object() {hole20})
3828: pattern23 = model.Patterns.AddByRectangular(1, array41, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
3829: stepName = "helpers.CheckFeature"
3830: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P07b"
3832: stepName = "helpers.BasePlane"
3833: plane1 = BasePlane(doc, "XY")
3834: stepName = "doc.ProfileSets.Add"
3835: ps2 = doc.ProfileSets.Add()
3836: stepName = "ps2.Profiles.Add"
3837: profile3 = ps2.Profiles.Add(plane1)
3838: stepName = "profile3.Lines2d.AddBy2Points"
3839: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
3840: stepName = "profile3.Lines2d.AddBy2Points"
3841: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
3842: stepName = "profile3.Lines2d.AddBy2Points"
3843: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
3844: stepName = "profile3.Lines2d.AddBy2Points"
3845: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3846: stepName = "profile3.Relations2d.AddKeypoint"
3847: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3848: stepName = "profile3.Relations2d.AddKeypoint"
3849: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3850: stepName = "profile3.Relations2d.AddKeypoint"
3851: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3852: stepName = "profile3.Relations2d.AddKeypoint"
3853: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3854: stepName = "profile3.Relations2d.AddFix"
3855: profile3.Relations2d.AddFix(line4)
3856: stepName = "profile3.Relations2d.AddFix"
3857: profile3.Relations2d.AddFix(line6)
3858: stepName = "profile3.Dimensions.Constraint"
3859: profile3.Dimensions.Constraint = False
3860: stepName = "profile3.Dimensions.AddLength"
3861: dimension8 = profile3.Dimensions.AddLength(line4)
3862: stepName = "profile3.Dimensions.AddLength"
3863: dimension9 = profile3.Dimensions.AddLength(line5)
3864: stepName = "profile3.End"
3865: validation10 = profile3.[End](12)
3866: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3867: stepName = "profile3.Visible"
3868: profile3.Visible = False
3869: stepName = "helpers.BodyVolume"
3870: volume11 = BodyVolume(doc)
3871: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3872: array42 = TypedArray("Profile", New Object() {profile3})
3873: model = doc.Models.AddFiniteExtrudedProtrusion(1, array42, PlaneSide(plane1, 2, 2), 0.005)
3874: stepName = "helpers.CheckFeature"
3875: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3876: stepName = "model.ExtrudedProtrusions.Item"
3877: feature12 = model.ExtrudedProtrusions.Item(1)
3878: stepName = "helpers.FaceAt"
3879: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
3880: stepName = "doc.RefPlanes.AddParallelByDistance"
3881: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3882: stepName = "doc.ProfileSets.Add"
3883: ps15 = doc.ProfileSets.Add()
3884: stepName = "ps15.Profiles.Add"
3885: profile16 = ps15.Profiles.Add(plane14)
3886: stepName = "profile16.Holes2d.Add"
3887: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
3888: stepName = "profile16.End"
3889: validation18 = profile16.[End](1)
3890: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
3891: stepName = "profile16.Visible"
3892: profile16.Visible = False
3893: stepName = "doc.HoleDataCollection.Add"
3894: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
3895: stepName = "helpers.BodyVolume"
3896: volume21 = BodyVolume(doc)
3897: stepName = "model.Holes.AddThroughAll"
3898: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
3899: stepName = "helpers.CheckFeature"
3900: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
3901: stepName = "helpers.BasePlane"
3902: plane22 = BasePlane(doc, "XY")
3903: stepName = "helpers.BodyVolume"
3904: volume24 = BodyVolume(doc)
3905: stepName = "model.Patterns.AddByRectangular"
3906: array43 = TypedArray("Hole", New Object() {hole20})
3907: pattern23 = model.Patterns.AddByRectangular(1, array43, plane22, 4, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
3908: stepName = "helpers.CheckFeature"
3909: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P08a"
3911: stepName = "helpers.BasePlane"
3912: plane1 = BasePlane(doc, "XY")
3913: stepName = "doc.ProfileSets.Add"
3914: ps2 = doc.ProfileSets.Add()
3915: stepName = "ps2.Profiles.Add"
3916: profile3 = ps2.Profiles.Add(plane1)
3917: stepName = "profile3.Circles2d.AddByCenterRadius"
3918: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
3919: stepName = "profile3.Relations2d.AddFix"
3920: profile3.Relations2d.AddFix(circle4)
3921: stepName = "profile3.Dimensions.Constraint"
3922: profile3.Dimensions.Constraint = False
3923: stepName = "profile3.Dimensions.AddCircularDiameter"
3924: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
3925: stepName = "profile3.End"
3926: validation6 = profile3.[End](12)
3927: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
3928: stepName = "profile3.Visible"
3929: profile3.Visible = False
3930: stepName = "helpers.BodyVolume"
3931: volume7 = BodyVolume(doc)
3932: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3933: array44 = TypedArray("Profile", New Object() {profile3})
3934: model = doc.Models.AddFiniteExtrudedProtrusion(1, array44, PlaneSide(plane1, 2, 2), 0.005)
3935: stepName = "helpers.CheckFeature"
3936: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3937: stepName = "model.ExtrudedProtrusions.Item"
3938: feature8 = model.ExtrudedProtrusions.Item(1)
3939: stepName = "helpers.FaceAt"
3940: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
3941: stepName = "doc.RefPlanes.AddParallelByDistance"
3942: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3943: stepName = "doc.ProfileSets.Add"
3944: ps11 = doc.ProfileSets.Add()
3945: stepName = "ps11.Profiles.Add"
3946: profile12 = ps11.Profiles.Add(plane10)
3947: stepName = "profile12.Holes2d.Add"
3948: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
3949: stepName = "profile12.End"
3950: validation14 = profile12.[End](1)
3951: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
3952: stepName = "profile12.Visible"
3953: profile12.Visible = False
3954: stepName = "doc.HoleDataCollection.Add"
3955: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
3956: stepName = "helpers.BodyVolume"
3957: volume17 = BodyVolume(doc)
3958: stepName = "model.Holes.AddThroughAll"
3959: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
3960: stepName = "helpers.CheckFeature"
3961: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
3962: stepName = "helpers.BasePlane"
3963: plane18 = BasePlane(doc, "XY")
3964: stepName = "helpers.BodyVolume"
3965: volume20 = BodyVolume(doc)
3966: stepName = "model.Patterns.AddByCircular"
3967: array45 = TypedArray("Hole", New Object() {hole16})
3968: array46 = TypedArray("Double", New Object() {0, 0, 0})
3969: pattern19 = model.Patterns.AddByCircular(1, array45, plane18, 6, 1.0471975511965976, array46, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
3970: stepName = "helpers.CheckFeature"
3971: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P08b"
3973: stepName = "helpers.BasePlane"
3974: plane1 = BasePlane(doc, "XY")
3975: stepName = "doc.ProfileSets.Add"
3976: ps2 = doc.ProfileSets.Add()
3977: stepName = "ps2.Profiles.Add"
3978: profile3 = ps2.Profiles.Add(plane1)
3979: stepName = "profile3.Circles2d.AddByCenterRadius"
3980: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
3981: stepName = "profile3.Relations2d.AddFix"
3982: profile3.Relations2d.AddFix(circle4)
3983: stepName = "profile3.Dimensions.Constraint"
3984: profile3.Dimensions.Constraint = False
3985: stepName = "profile3.Dimensions.AddCircularDiameter"
3986: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
3987: stepName = "profile3.End"
3988: validation6 = profile3.[End](12)
3989: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
3990: stepName = "profile3.Visible"
3991: profile3.Visible = False
3992: stepName = "helpers.BodyVolume"
3993: volume7 = BodyVolume(doc)
3994: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3995: array47 = TypedArray("Profile", New Object() {profile3})
3996: model = doc.Models.AddFiniteExtrudedProtrusion(1, array47, PlaneSide(plane1, 2, 2), 0.005)
3997: stepName = "helpers.CheckFeature"
3998: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3999: stepName = "model.ExtrudedProtrusions.Item"
4000: feature8 = model.ExtrudedProtrusions.Item(1)
4001: stepName = "helpers.FaceAt"
4002: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
4003: stepName = "doc.RefPlanes.AddParallelByDistance"
4004: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4005: stepName = "doc.ProfileSets.Add"
4006: ps11 = doc.ProfileSets.Add()
4007: stepName = "ps11.Profiles.Add"
4008: profile12 = ps11.Profiles.Add(plane10)
4009: stepName = "profile12.Holes2d.Add"
4010: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
4011: stepName = "profile12.End"
4012: validation14 = profile12.[End](1)
4013: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
4014: stepName = "profile12.Visible"
4015: profile12.Visible = False
4016: stepName = "doc.HoleDataCollection.Add"
4017: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
4018: stepName = "helpers.BodyVolume"
4019: volume17 = BodyVolume(doc)
4020: stepName = "model.Holes.AddThroughAll"
4021: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
4022: stepName = "helpers.CheckFeature"
4023: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
4024: stepName = "helpers.BasePlane"
4025: plane18 = BasePlane(doc, "XY")
4026: stepName = "helpers.BodyVolume"
4027: volume20 = BodyVolume(doc)
4028: stepName = "model.Patterns.AddByCircular"
4029: array48 = TypedArray("Hole", New Object() {hole16})
4030: array49 = TypedArray("Double", New Object() {0, 0, 0})
4031: pattern19 = model.Patterns.AddByCircular(1, array48, plane18, 8, 0.7853981633974483, array49, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
4032: stepName = "helpers.CheckFeature"
4033: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P09a"
4035: stepName = "helpers.BasePlane"
4036: plane1 = BasePlane(doc, "XY")
4037: stepName = "doc.ProfileSets.Add"
4038: ps2 = doc.ProfileSets.Add()
4039: stepName = "ps2.Profiles.Add"
4040: profile3 = ps2.Profiles.Add(plane1)
4041: stepName = "profile3.Lines2d.AddBy2Points"
4042: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4043: stepName = "profile3.Lines2d.AddBy2Points"
4044: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4045: stepName = "profile3.Lines2d.AddBy2Points"
4046: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4047: stepName = "profile3.Lines2d.AddBy2Points"
4048: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4049: stepName = "profile3.Relations2d.AddKeypoint"
4050: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4051: stepName = "profile3.Relations2d.AddKeypoint"
4052: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4053: stepName = "profile3.Relations2d.AddKeypoint"
4054: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4055: stepName = "profile3.Relations2d.AddKeypoint"
4056: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4057: stepName = "profile3.Relations2d.AddFix"
4058: profile3.Relations2d.AddFix(line4)
4059: stepName = "profile3.Relations2d.AddFix"
4060: profile3.Relations2d.AddFix(line6)
4061: stepName = "profile3.Dimensions.Constraint"
4062: profile3.Dimensions.Constraint = False
4063: stepName = "profile3.Dimensions.AddLength"
4064: dimension8 = profile3.Dimensions.AddLength(line4)
4065: stepName = "profile3.Dimensions.AddLength"
4066: dimension9 = profile3.Dimensions.AddLength(line5)
4067: stepName = "profile3.End"
4068: validation10 = profile3.[End](12)
4069: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4070: stepName = "profile3.Visible"
4071: profile3.Visible = False
4072: stepName = "helpers.BodyVolume"
4073: volume11 = BodyVolume(doc)
4074: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4075: array50 = TypedArray("Profile", New Object() {profile3})
4076: model = doc.Models.AddFiniteExtrudedProtrusion(1, array50, PlaneSide(plane1, 2, 2), 0.01)
4077: stepName = "helpers.CheckFeature"
4078: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4079: stepName = "model.ExtrudedProtrusions.Item"
4080: feature12 = model.ExtrudedProtrusions.Item(1)
4081: stepName = "helpers.FaceAt"
4082: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
4083: stepName = "doc.RefPlanes.AddParallelByDistance"
4084: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4085: stepName = "doc.ProfileSets.Add"
4086: ps15 = doc.ProfileSets.Add()
4087: stepName = "ps15.Profiles.Add"
4088: profile16 = ps15.Profiles.Add(plane14)
4089: stepName = "profile16.Lines2d.AddBy2Points"
4090: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
4091: stepName = "profile16.Lines2d.AddBy2Points"
4092: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
4093: stepName = "profile16.Lines2d.AddBy2Points"
4094: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
4095: stepName = "profile16.Lines2d.AddBy2Points"
4096: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
4097: stepName = "profile16.Relations2d.AddKeypoint"
4098: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
4099: stepName = "profile16.Relations2d.AddKeypoint"
4100: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
4101: stepName = "profile16.Relations2d.AddKeypoint"
4102: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
4103: stepName = "profile16.Relations2d.AddKeypoint"
4104: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
4105: stepName = "profile16.Relations2d.AddFix"
4106: profile16.Relations2d.AddFix(line17)
4107: stepName = "profile16.Relations2d.AddFix"
4108: profile16.Relations2d.AddFix(line19)
4109: stepName = "profile16.Dimensions.Constraint"
4110: profile16.Dimensions.Constraint = False
4111: stepName = "profile16.Dimensions.AddLength"
4112: dimension21 = profile16.Dimensions.AddLength(line17)
4113: stepName = "profile16.Dimensions.AddLength"
4114: dimension22 = profile16.Dimensions.AddLength(line18)
4115: stepName = "profile16.End"
4116: validation23 = profile16.[End](1)
4117: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
4118: stepName = "profile16.Visible"
4119: profile16.Visible = False
4120: stepName = "helpers.BodyVolume"
4121: volume25 = BodyVolume(doc)
4122: stepName = "model.ExtrudedProtrusions.AddFinite"
4123: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
4124: stepName = "helpers.CheckFeature"
4125: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
4126: stepName = "helpers.BasePlane"
4127: plane26 = BasePlane(doc, "XZ")
4128: stepName = "helpers.BodyVolume"
4129: volume28 = BodyVolume(doc)
4130: stepName = "model.MirrorCopies.Add"
4131: array51 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
4132: mirror27 = model.MirrorCopies.Add(plane26, 1, array51)
4133: stepName = "helpers.CheckFeature"
4134: CheckFeature(doc, mirror27, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P09b"
4136: stepName = "helpers.BasePlane"
4137: plane1 = BasePlane(doc, "XY")
4138: stepName = "doc.ProfileSets.Add"
4139: ps2 = doc.ProfileSets.Add()
4140: stepName = "ps2.Profiles.Add"
4141: profile3 = ps2.Profiles.Add(plane1)
4142: stepName = "profile3.Lines2d.AddBy2Points"
4143: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4144: stepName = "profile3.Lines2d.AddBy2Points"
4145: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4146: stepName = "profile3.Lines2d.AddBy2Points"
4147: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4148: stepName = "profile3.Lines2d.AddBy2Points"
4149: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4150: stepName = "profile3.Relations2d.AddKeypoint"
4151: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4152: stepName = "profile3.Relations2d.AddKeypoint"
4153: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4154: stepName = "profile3.Relations2d.AddKeypoint"
4155: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4156: stepName = "profile3.Relations2d.AddKeypoint"
4157: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4158: stepName = "profile3.Relations2d.AddFix"
4159: profile3.Relations2d.AddFix(line4)
4160: stepName = "profile3.Relations2d.AddFix"
4161: profile3.Relations2d.AddFix(line6)
4162: stepName = "profile3.Dimensions.Constraint"
4163: profile3.Dimensions.Constraint = False
4164: stepName = "profile3.Dimensions.AddLength"
4165: dimension8 = profile3.Dimensions.AddLength(line4)
4166: stepName = "profile3.Dimensions.AddLength"
4167: dimension9 = profile3.Dimensions.AddLength(line5)
4168: stepName = "profile3.End"
4169: validation10 = profile3.[End](12)
4170: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4171: stepName = "profile3.Visible"
4172: profile3.Visible = False
4173: stepName = "helpers.BodyVolume"
4174: volume11 = BodyVolume(doc)
4175: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4176: array52 = TypedArray("Profile", New Object() {profile3})
4177: model = doc.Models.AddFiniteExtrudedProtrusion(1, array52, PlaneSide(plane1, 2, 2), 0.01)
4178: stepName = "helpers.CheckFeature"
4179: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4180: stepName = "model.ExtrudedProtrusions.Item"
4181: feature12 = model.ExtrudedProtrusions.Item(1)
4182: stepName = "helpers.FaceAt"
4183: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
4184: stepName = "doc.RefPlanes.AddParallelByDistance"
4185: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4186: stepName = "doc.ProfileSets.Add"
4187: ps15 = doc.ProfileSets.Add()
4188: stepName = "ps15.Profiles.Add"
4189: profile16 = ps15.Profiles.Add(plane14)
4190: stepName = "profile16.Lines2d.AddBy2Points"
4191: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1))
4192: stepName = "profile16.Lines2d.AddBy2Points"
4193: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1))
4194: stepName = "profile16.Lines2d.AddBy2Points"
4195: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1))
4196: stepName = "profile16.Lines2d.AddBy2Points"
4197: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1))
4198: stepName = "profile16.Relations2d.AddKeypoint"
4199: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
4200: stepName = "profile16.Relations2d.AddKeypoint"
4201: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
4202: stepName = "profile16.Relations2d.AddKeypoint"
4203: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
4204: stepName = "profile16.Relations2d.AddKeypoint"
4205: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
4206: stepName = "profile16.Relations2d.AddFix"
4207: profile16.Relations2d.AddFix(line17)
4208: stepName = "profile16.Relations2d.AddFix"
4209: profile16.Relations2d.AddFix(line19)
4210: stepName = "profile16.Dimensions.Constraint"
4211: profile16.Dimensions.Constraint = False
4212: stepName = "profile16.Dimensions.AddLength"
4213: dimension21 = profile16.Dimensions.AddLength(line17)
4214: stepName = "profile16.Dimensions.AddLength"
4215: dimension22 = profile16.Dimensions.AddLength(line18)
4216: stepName = "profile16.End"
4217: validation23 = profile16.[End](1)
4218: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
4219: stepName = "profile16.Visible"
4220: profile16.Visible = False
4221: stepName = "helpers.BodyVolume"
4222: volume25 = BodyVolume(doc)
4223: stepName = "model.ExtrudedProtrusions.AddFinite"
4224: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
4225: stepName = "helpers.CheckFeature"
4226: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
4227: stepName = "helpers.BasePlane"
4228: plane26 = BasePlane(doc, "XZ")
4229: stepName = "helpers.BodyVolume"
4230: volume28 = BodyVolume(doc)
4231: stepName = "model.MirrorCopies.Add"
4232: array53 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
4233: mirror27 = model.MirrorCopies.Add(plane26, 1, array53)
4234: stepName = "helpers.CheckFeature"
4235: CheckFeature(doc, mirror27, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P10a"
4237: stepName = "helpers.BasePlane"
4238: plane1 = BasePlane(doc, "XY")
4239: stepName = "doc.ProfileSets.Add"
4240: ps2 = doc.ProfileSets.Add()
4241: stepName = "ps2.Profiles.Add"
4242: profile3 = ps2.Profiles.Add(plane1)
4243: stepName = "profile3.Lines2d.AddBy2Points"
4244: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
4245: stepName = "profile3.Dimensions.Constraint"
4246: profile3.Dimensions.Constraint = False
4247: stepName = "profile3.Dimensions.AddLength"
4248: dimension5 = profile3.Dimensions.AddLength(line4)
4249: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
4250: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
4251: stepName = "profile3.Dimensions.Constraint"
4252: profile3.Dimensions.Constraint = False
4253: stepName = "profile3.Dimensions.AddCircularDiameter"
4254: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
4255: stepName = "profile3.Lines2d.AddBy2Points"
4256: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
4257: stepName = "profile3.Dimensions.Constraint"
4258: profile3.Dimensions.Constraint = False
4259: stepName = "profile3.Dimensions.AddLength"
4260: dimension9 = profile3.Dimensions.AddLength(line8)
4261: stepName = "profile3.Relations2d.AddKeypoint"
4262: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
4263: stepName = "profile3.Relations2d.AddKeypoint"
4264: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
4265: stepName = "profile3.Relations2d.AddFix"
4266: profile3.Relations2d.AddFix(line4)
4267: stepName = "profile3.End"
4268: validation10 = profile3.[End](12)
4269: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4270: stepName = "profile3.Visible"
4271: profile3.Visible = False
4272: stepName = "helpers.BasePlane"
4273: plane11 = BasePlane(doc, "YZ")
4274: stepName = "doc.ProfileSets.Add"
4275: ps12 = doc.ProfileSets.Add()
4276: stepName = "ps12.Profiles.Add"
4277: profile13 = ps12.Profiles.Add(plane11)
4278: stepName = "profile13.Circles2d.AddByCenterRadius"
4279: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.002)
4280: stepName = "profile13.Relations2d.AddFix"
4281: profile13.Relations2d.AddFix(circle14)
4282: stepName = "profile13.Dimensions.Constraint"
4283: profile13.Dimensions.Constraint = False
4284: stepName = "profile13.Dimensions.AddCircularDiameter"
4285: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
4286: stepName = "profile13.End"
4287: validation16 = profile13.[End](1)
4288: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
4289: stepName = "profile13.Visible"
4290: profile13.Visible = False
4291: stepName = "helpers.BodyVolume"
4292: volume17 = BodyVolume(doc)
4293: stepName = "doc.Models.AddSweptProtrusion"
4294: array54 = TypedArray("Profile", New Object() {profile3})
4295: array55 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
4296: array56 = TypedArray("Profile", New Object() {profile13})
4297: array57 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
4298: array58 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
4299: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array54, array55, 1, array56, array57, array58, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
4300: stepName = "helpers.CheckFeature"
4301: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
4302: stepName = "model.SweptProtrusions.Item"
4303: feature18 = model.SweptProtrusions.Item(1)
            Case "P10b"
4305: stepName = "helpers.BasePlane"
4306: plane1 = BasePlane(doc, "XY")
4307: stepName = "doc.ProfileSets.Add"
4308: ps2 = doc.ProfileSets.Add()
4309: stepName = "ps2.Profiles.Add"
4310: profile3 = ps2.Profiles.Add(plane1)
4311: stepName = "profile3.Lines2d.AddBy2Points"
4312: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
4313: stepName = "profile3.Dimensions.Constraint"
4314: profile3.Dimensions.Constraint = False
4315: stepName = "profile3.Dimensions.AddLength"
4316: dimension5 = profile3.Dimensions.AddLength(line4)
4317: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
4318: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
4319: stepName = "profile3.Dimensions.Constraint"
4320: profile3.Dimensions.Constraint = False
4321: stepName = "profile3.Dimensions.AddCircularDiameter"
4322: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
4323: stepName = "profile3.Lines2d.AddBy2Points"
4324: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
4325: stepName = "profile3.Dimensions.Constraint"
4326: profile3.Dimensions.Constraint = False
4327: stepName = "profile3.Dimensions.AddLength"
4328: dimension9 = profile3.Dimensions.AddLength(line8)
4329: stepName = "profile3.Relations2d.AddKeypoint"
4330: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
4331: stepName = "profile3.Relations2d.AddKeypoint"
4332: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
4333: stepName = "profile3.Relations2d.AddFix"
4334: profile3.Relations2d.AddFix(line4)
4335: stepName = "profile3.End"
4336: validation10 = profile3.[End](12)
4337: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4338: stepName = "profile3.Visible"
4339: profile3.Visible = False
4340: stepName = "helpers.BasePlane"
4341: plane11 = BasePlane(doc, "YZ")
4342: stepName = "doc.ProfileSets.Add"
4343: ps12 = doc.ProfileSets.Add()
4344: stepName = "ps12.Profiles.Add"
4345: profile13 = ps12.Profiles.Add(plane11)
4346: stepName = "profile13.Circles2d.AddByCenterRadius"
4347: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.0025)
4348: stepName = "profile13.Relations2d.AddFix"
4349: profile13.Relations2d.AddFix(circle14)
4350: stepName = "profile13.Dimensions.Constraint"
4351: profile13.Dimensions.Constraint = False
4352: stepName = "profile13.Dimensions.AddCircularDiameter"
4353: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
4354: stepName = "profile13.End"
4355: validation16 = profile13.[End](1)
4356: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
4357: stepName = "profile13.Visible"
4358: profile13.Visible = False
4359: stepName = "helpers.BodyVolume"
4360: volume17 = BodyVolume(doc)
4361: stepName = "doc.Models.AddSweptProtrusion"
4362: array59 = TypedArray("Profile", New Object() {profile3})
4363: array60 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
4364: array61 = TypedArray("Profile", New Object() {profile13})
4365: array62 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
4366: array63 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
4367: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array59, array60, 1, array61, array62, array63, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
4368: stepName = "helpers.CheckFeature"
4369: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
4370: stepName = "model.SweptProtrusions.Item"
4371: feature18 = model.SweptProtrusions.Item(1)
            Case "P11a"
4373: stepName = "helpers.BasePlane"
4374: plane1 = BasePlane(doc, "XY")
4375: stepName = "doc.ProfileSets.Add"
4376: ps2 = doc.ProfileSets.Add()
4377: stepName = "ps2.Profiles.Add"
4378: profile3 = ps2.Profiles.Add(plane1)
4379: stepName = "profile3.Lines2d.AddBy2Points"
4380: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
4381: stepName = "profile3.Lines2d.AddBy2Points"
4382: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
4383: stepName = "profile3.Lines2d.AddBy2Points"
4384: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
4385: stepName = "profile3.Lines2d.AddBy2Points"
4386: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
4387: stepName = "profile3.Relations2d.AddKeypoint"
4388: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4389: stepName = "profile3.Relations2d.AddKeypoint"
4390: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4391: stepName = "profile3.Relations2d.AddKeypoint"
4392: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4393: stepName = "profile3.Relations2d.AddKeypoint"
4394: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4395: stepName = "profile3.Relations2d.AddFix"
4396: profile3.Relations2d.AddFix(line4)
4397: stepName = "profile3.Relations2d.AddFix"
4398: profile3.Relations2d.AddFix(line6)
4399: stepName = "profile3.Dimensions.Constraint"
4400: profile3.Dimensions.Constraint = False
4401: stepName = "profile3.Dimensions.AddLength"
4402: dimension8 = profile3.Dimensions.AddLength(line4)
4403: stepName = "profile3.Dimensions.AddLength"
4404: dimension9 = profile3.Dimensions.AddLength(line5)
4405: stepName = "profile3.End"
4406: validation10 = profile3.[End](1)
4407: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4408: stepName = "profile3.Visible"
4409: profile3.Visible = False
4410: stepName = "helpers.BasePlane"
4411: plane11 = BasePlane(doc, "XY")
4412: stepName = "doc.RefPlanes.AddParallelByDistance"
4413: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 2, 2))
4414: stepName = "doc.ProfileSets.Add"
4415: ps13 = doc.ProfileSets.Add()
4416: stepName = "ps13.Profiles.Add"
4417: profile14 = ps13.Profiles.Add(plane12)
4418: stepName = "profile14.Circles2d.AddByCenterRadius"
4419: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.03, 0), Coordinate(profile14, 0.0, 0.0, 0.03, 1), 0.005)
4420: stepName = "profile14.Relations2d.AddFix"
4421: profile14.Relations2d.AddFix(circle15)
4422: stepName = "profile14.Dimensions.Constraint"
4423: profile14.Dimensions.Constraint = False
4424: stepName = "profile14.Dimensions.AddCircularDiameter"
4425: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
4426: stepName = "profile14.End"
4427: validation17 = profile14.[End](1)
4428: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
4429: stepName = "profile14.Visible"
4430: profile14.Visible = False
4431: stepName = "helpers.ValidateLoftSections"
4432: array64 = TypedArray("Profile", New Object() {profile3, profile14})
4433: array65 = TypedArray("Object", New Object() {plane1, plane12})
4434: ValidateLoftSections(array64, array65)
4435: stepName = "helpers.BodyVolume"
4436: volume18 = BodyVolume(doc)
4437: stepName = "doc.Models.AddLoftedProtrusion"
4438: array66 = TypedArray("Profile", New Object() {profile3, profile14})
4439: array67 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
4440: array68 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1)}), TypedArray("Double", New Object() {0, 0})})
4441: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array66, array67, array68, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
4442: stepName = "helpers.CheckFeature"
4443: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
4444: stepName = "model.LoftedProtrusions.Item"
4445: feature19 = model.LoftedProtrusions.Item(1)
            Case "P11b"
4447: stepName = "helpers.BasePlane"
4448: plane1 = BasePlane(doc, "XY")
4449: stepName = "doc.ProfileSets.Add"
4450: ps2 = doc.ProfileSets.Add()
4451: stepName = "ps2.Profiles.Add"
4452: profile3 = ps2.Profiles.Add(plane1)
4453: stepName = "profile3.Lines2d.AddBy2Points"
4454: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
4455: stepName = "profile3.Lines2d.AddBy2Points"
4456: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
4457: stepName = "profile3.Lines2d.AddBy2Points"
4458: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
4459: stepName = "profile3.Lines2d.AddBy2Points"
4460: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
4461: stepName = "profile3.Relations2d.AddKeypoint"
4462: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4463: stepName = "profile3.Relations2d.AddKeypoint"
4464: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4465: stepName = "profile3.Relations2d.AddKeypoint"
4466: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4467: stepName = "profile3.Relations2d.AddKeypoint"
4468: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4469: stepName = "profile3.Relations2d.AddFix"
4470: profile3.Relations2d.AddFix(line4)
4471: stepName = "profile3.Relations2d.AddFix"
4472: profile3.Relations2d.AddFix(line6)
4473: stepName = "profile3.Dimensions.Constraint"
4474: profile3.Dimensions.Constraint = False
4475: stepName = "profile3.Dimensions.AddLength"
4476: dimension8 = profile3.Dimensions.AddLength(line4)
4477: stepName = "profile3.Dimensions.AddLength"
4478: dimension9 = profile3.Dimensions.AddLength(line5)
4479: stepName = "profile3.End"
4480: validation10 = profile3.[End](1)
4481: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4482: stepName = "profile3.Visible"
4483: profile3.Visible = False
4484: stepName = "helpers.BasePlane"
4485: plane11 = BasePlane(doc, "XY")
4486: stepName = "doc.RefPlanes.AddParallelByDistance"
4487: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.04, PlaneSide(plane11, 2, 2))
4488: stepName = "doc.ProfileSets.Add"
4489: ps13 = doc.ProfileSets.Add()
4490: stepName = "ps13.Profiles.Add"
4491: profile14 = ps13.Profiles.Add(plane12)
4492: stepName = "profile14.Circles2d.AddByCenterRadius"
4493: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.04, 0), Coordinate(profile14, 0.0, 0.0, 0.04, 1), 0.005)
4494: stepName = "profile14.Relations2d.AddFix"
4495: profile14.Relations2d.AddFix(circle15)
4496: stepName = "profile14.Dimensions.Constraint"
4497: profile14.Dimensions.Constraint = False
4498: stepName = "profile14.Dimensions.AddCircularDiameter"
4499: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
4500: stepName = "profile14.End"
4501: validation17 = profile14.[End](1)
4502: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
4503: stepName = "profile14.Visible"
4504: profile14.Visible = False
4505: stepName = "helpers.ValidateLoftSections"
4506: array69 = TypedArray("Profile", New Object() {profile3, profile14})
4507: array70 = TypedArray("Object", New Object() {plane1, plane12})
4508: ValidateLoftSections(array69, array70)
4509: stepName = "helpers.BodyVolume"
4510: volume18 = BodyVolume(doc)
4511: stepName = "doc.Models.AddLoftedProtrusion"
4512: array71 = TypedArray("Profile", New Object() {profile3, profile14})
4513: array72 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
4514: array73 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1)}), TypedArray("Double", New Object() {0, 0})})
4515: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array71, array72, array73, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
4516: stepName = "helpers.CheckFeature"
4517: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
4518: stepName = "model.LoftedProtrusions.Item"
4519: feature19 = model.LoftedProtrusions.Item(1)
            Case "P12a"
4521: stepName = "helpers.ParametricPlate"
4522: model = ParametricPlate(doc, "plate_w", 20, 30, 10, "plate_w/2")
4523: stepName = "helpers.CheckFeature"
4524: CheckFeature(doc, model, 0.0, "add", "parametric plate", True)
            Case "P12b"
4526: stepName = "helpers.ParametricPlate"
4527: model = ParametricPlate(doc, "plate_w", 25, 30, 12.5, "plate_w/2")
4528: stepName = "helpers.CheckFeature"
4529: CheckFeature(doc, model, 0.0, "add", "parametric plate", True)
            Case "P13a"
4531: stepName = "helpers.BasePlane"
4532: plane1 = BasePlane(doc, "XY")
4533: stepName = "doc.RefPlanes.AddParallelByDistance"
4534: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.015, PlaneSide(plane1, 2, 2))
4535: stepName = "doc.ProfileSets.Add"
4536: ps3 = doc.ProfileSets.Add()
4537: stepName = "ps3.Profiles.Add"
4538: profile4 = ps3.Profiles.Add(plane2)
4539: stepName = "profile4.Circles2d.AddByCenterRadius"
4540: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.015, 0), Coordinate(profile4, 0.0, 0.0, 0.015, 1), 0.005)
4541: stepName = "profile4.Relations2d.AddFix"
4542: profile4.Relations2d.AddFix(circle5)
4543: stepName = "profile4.Dimensions.Constraint"
4544: profile4.Dimensions.Constraint = False
4545: stepName = "profile4.Dimensions.AddCircularDiameter"
4546: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
4547: stepName = "profile4.End"
4548: validation7 = profile4.[End](12)
4549: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
4550: stepName = "profile4.Visible"
4551: profile4.Visible = False
4552: stepName = "helpers.BodyVolume"
4553: volume8 = BodyVolume(doc)
4554: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4555: array74 = TypedArray("Profile", New Object() {profile4})
4556: model = doc.Models.AddFiniteExtrudedProtrusion(1, array74, PlaneSide(plane2, 2, 2), 0.005)
4557: stepName = "helpers.CheckFeature"
4558: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4559: stepName = "model.ExtrudedProtrusions.Item"
4560: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P13b"
4562: stepName = "helpers.BasePlane"
4563: plane1 = BasePlane(doc, "XY")
4564: stepName = "doc.RefPlanes.AddParallelByDistance"
4565: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.02, PlaneSide(plane1, 2, 2))
4566: stepName = "doc.ProfileSets.Add"
4567: ps3 = doc.ProfileSets.Add()
4568: stepName = "ps3.Profiles.Add"
4569: profile4 = ps3.Profiles.Add(plane2)
4570: stepName = "profile4.Circles2d.AddByCenterRadius"
4571: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.02, 0), Coordinate(profile4, 0.0, 0.0, 0.02, 1), 0.005)
4572: stepName = "profile4.Relations2d.AddFix"
4573: profile4.Relations2d.AddFix(circle5)
4574: stepName = "profile4.Dimensions.Constraint"
4575: profile4.Dimensions.Constraint = False
4576: stepName = "profile4.Dimensions.AddCircularDiameter"
4577: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
4578: stepName = "profile4.End"
4579: validation7 = profile4.[End](12)
4580: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
4581: stepName = "profile4.Visible"
4582: profile4.Visible = False
4583: stepName = "helpers.BodyVolume"
4584: volume8 = BodyVolume(doc)
4585: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4586: array75 = TypedArray("Profile", New Object() {profile4})
4587: model = doc.Models.AddFiniteExtrudedProtrusion(1, array75, PlaneSide(plane2, 2, 2), 0.005)
4588: stepName = "helpers.CheckFeature"
4589: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4590: stepName = "model.ExtrudedProtrusions.Item"
4591: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P14a"
4593: stepName = "helpers.Path3D"
4594: array76 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 0.02, 0.0, 0.0, 0.02, 0.02, 0.01})
4595: path1 = Path3D(doc, array76)
4596: stepName = "helpers.BasePlane"
4597: plane2 = BasePlane(doc, "YZ")
4598: stepName = "doc.ProfileSets.Add"
4599: ps3 = doc.ProfileSets.Add()
4600: stepName = "ps3.Profiles.Add"
4601: profile4 = ps3.Profiles.Add(plane2)
4602: stepName = "profile4.Circles2d.AddByCenterRadius"
4603: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.0, 0), Coordinate(profile4, 0.0, 0.0, 0.0, 1), 0.0015)
4604: stepName = "profile4.Relations2d.AddFix"
4605: profile4.Relations2d.AddFix(circle5)
4606: stepName = "profile4.Dimensions.Constraint"
4607: profile4.Dimensions.Constraint = False
4608: stepName = "profile4.Dimensions.AddCircularDiameter"
4609: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
4610: stepName = "profile4.End"
4611: validation7 = profile4.[End](1)
4612: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
4613: stepName = "profile4.Visible"
4614: profile4.Visible = False
4615: stepName = "helpers.BodyVolume"
4616: volume8 = BodyVolume(doc)
4617: stepName = "helpers.Sweep3D"
4618: model = Sweep3D(doc, path1, profile4)
4619: stepName = "helpers.CheckFeature"
4620: CheckFeature(doc, model, volume8, "add", "doc.Models.AddSweptProtrusion", True)
4621: stepName = "model.SweptProtrusions.Item"
4622: feature9 = model.SweptProtrusions.Item(1)
            Case "P14b"
4624: stepName = "helpers.Path3D"
4625: array77 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 0.02, 0.0, 0.0, 0.02, 0.02, 0.015})
4626: path1 = Path3D(doc, array77)
4627: stepName = "helpers.BasePlane"
4628: plane2 = BasePlane(doc, "YZ")
4629: stepName = "doc.ProfileSets.Add"
4630: ps3 = doc.ProfileSets.Add()
4631: stepName = "ps3.Profiles.Add"
4632: profile4 = ps3.Profiles.Add(plane2)
4633: stepName = "profile4.Circles2d.AddByCenterRadius"
4634: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.0, 0), Coordinate(profile4, 0.0, 0.0, 0.0, 1), 0.0015)
4635: stepName = "profile4.Relations2d.AddFix"
4636: profile4.Relations2d.AddFix(circle5)
4637: stepName = "profile4.Dimensions.Constraint"
4638: profile4.Dimensions.Constraint = False
4639: stepName = "profile4.Dimensions.AddCircularDiameter"
4640: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
4641: stepName = "profile4.End"
4642: validation7 = profile4.[End](1)
4643: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
4644: stepName = "profile4.Visible"
4645: profile4.Visible = False
4646: stepName = "helpers.BodyVolume"
4647: volume8 = BodyVolume(doc)
4648: stepName = "helpers.Sweep3D"
4649: model = Sweep3D(doc, path1, profile4)
4650: stepName = "helpers.CheckFeature"
4651: CheckFeature(doc, model, volume8, "add", "doc.Models.AddSweptProtrusion", True)
4652: stepName = "model.SweptProtrusions.Item"
4653: feature9 = model.SweptProtrusions.Item(1)
            Case "P15a"
4655: stepName = "helpers.BasePlane"
4656: plane1 = BasePlane(doc, "XY")
4657: stepName = "doc.ProfileSets.Add"
4658: ps2 = doc.ProfileSets.Add()
4659: stepName = "ps2.Profiles.Add"
4660: profile3 = ps2.Profiles.Add(plane1)
4661: stepName = "profile3.Lines2d.AddBy2Points"
4662: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4663: stepName = "profile3.Lines2d.AddBy2Points"
4664: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4665: stepName = "profile3.Lines2d.AddBy2Points"
4666: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4667: stepName = "profile3.Lines2d.AddBy2Points"
4668: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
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
4692: stepName = "helpers.BodyVolume"
4693: volume11 = BodyVolume(doc)
4694: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4695: array78 = TypedArray("Profile", New Object() {profile3})
4696: model = doc.Models.AddFiniteExtrudedProtrusion(1, array78, PlaneSide(plane1, 2, 2), 0.01)
4697: stepName = "helpers.CheckFeature"
4698: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4699: stepName = "model.ExtrudedProtrusions.Item"
4700: feature12 = model.ExtrudedProtrusions.Item(1)
4701: stepName = "helpers.ApplyAppearance"
4702: ApplyAppearance(doc, model, "red", "model")
            Case "P15b"
4704: stepName = "helpers.BasePlane"
4705: plane1 = BasePlane(doc, "XY")
4706: stepName = "doc.ProfileSets.Add"
4707: ps2 = doc.ProfileSets.Add()
4708: stepName = "ps2.Profiles.Add"
4709: profile3 = ps2.Profiles.Add(plane1)
4710: stepName = "profile3.Lines2d.AddBy2Points"
4711: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4712: stepName = "profile3.Lines2d.AddBy2Points"
4713: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4714: stepName = "profile3.Lines2d.AddBy2Points"
4715: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4716: stepName = "profile3.Lines2d.AddBy2Points"
4717: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4718: stepName = "profile3.Relations2d.AddKeypoint"
4719: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4720: stepName = "profile3.Relations2d.AddKeypoint"
4721: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4722: stepName = "profile3.Relations2d.AddKeypoint"
4723: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4724: stepName = "profile3.Relations2d.AddKeypoint"
4725: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4726: stepName = "profile3.Relations2d.AddFix"
4727: profile3.Relations2d.AddFix(line4)
4728: stepName = "profile3.Relations2d.AddFix"
4729: profile3.Relations2d.AddFix(line6)
4730: stepName = "profile3.Dimensions.Constraint"
4731: profile3.Dimensions.Constraint = False
4732: stepName = "profile3.Dimensions.AddLength"
4733: dimension8 = profile3.Dimensions.AddLength(line4)
4734: stepName = "profile3.Dimensions.AddLength"
4735: dimension9 = profile3.Dimensions.AddLength(line5)
4736: stepName = "profile3.End"
4737: validation10 = profile3.[End](12)
4738: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4739: stepName = "profile3.Visible"
4740: profile3.Visible = False
4741: stepName = "helpers.BodyVolume"
4742: volume11 = BodyVolume(doc)
4743: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4744: array79 = TypedArray("Profile", New Object() {profile3})
4745: model = doc.Models.AddFiniteExtrudedProtrusion(1, array79, PlaneSide(plane1, 2, 2), 0.01)
4746: stepName = "helpers.CheckFeature"
4747: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4748: stepName = "model.ExtrudedProtrusions.Item"
4749: feature12 = model.ExtrudedProtrusions.Item(1)
4750: stepName = "helpers.ApplyAppearance"
4751: ApplyAppearance(doc, model, "red", "model")
4752: stepName = "helpers.ApplyAppearance"
4753: ApplyAppearance(doc, model, "red", "model")
4754: stepName = "helpers.FaceAt"
4755: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
4756: stepName = "helpers.ApplyAppearance"
4757: ApplyAppearance(doc, face13, "blue", "face")
            Case "P16a"
4759: stepName = "helpers.BasePlane"
4760: plane1 = BasePlane(doc, "XY")
4761: stepName = "doc.ProfileSets.Add"
4762: ps2 = doc.ProfileSets.Add()
4763: stepName = "ps2.Profiles.Add"
4764: profile3 = ps2.Profiles.Add(plane1)
4765: stepName = "profile3.Circles2d.AddByCenterRadius"
4766: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
4767: stepName = "profile3.Relations2d.AddFix"
4768: profile3.Relations2d.AddFix(circle4)
4769: stepName = "profile3.Dimensions.Constraint"
4770: profile3.Dimensions.Constraint = False
4771: stepName = "profile3.Dimensions.AddCircularDiameter"
4772: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
4773: stepName = "profile3.End"
4774: validation6 = profile3.[End](12)
4775: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
4776: stepName = "profile3.Visible"
4777: profile3.Visible = False
4778: stepName = "helpers.BodyVolume"
4779: volume7 = BodyVolume(doc)
4780: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4781: array80 = TypedArray("Profile", New Object() {profile3})
4782: model = doc.Models.AddFiniteExtrudedProtrusion(1, array80, PlaneSide(plane1, 2, 2), 0.02)
4783: stepName = "helpers.CheckFeature"
4784: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4785: stepName = "model.ExtrudedProtrusions.Item"
4786: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "S01a"
4788: stepName = "helpers.BasePlane"
4789: plane1 = BasePlane(doc, "XY")
4790: stepName = "doc.ProfileSets.Add"
4791: ps2 = doc.ProfileSets.Add()
4792: stepName = "ps2.Profiles.Add"
4793: profile3 = ps2.Profiles.Add(plane1)
4794: stepName = "profile3.Lines2d.AddBy2Points"
4795: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4796: stepName = "profile3.Lines2d.AddBy2Points"
4797: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4798: stepName = "profile3.Lines2d.AddBy2Points"
4799: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4800: stepName = "profile3.Lines2d.AddBy2Points"
4801: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4802: stepName = "profile3.Relations2d.AddKeypoint"
4803: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4804: stepName = "profile3.Relations2d.AddKeypoint"
4805: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4806: stepName = "profile3.Relations2d.AddKeypoint"
4807: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4808: stepName = "profile3.Relations2d.AddKeypoint"
4809: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4810: stepName = "profile3.Relations2d.AddFix"
4811: profile3.Relations2d.AddFix(line4)
4812: stepName = "profile3.Relations2d.AddFix"
4813: profile3.Relations2d.AddFix(line6)
4814: stepName = "profile3.Dimensions.Constraint"
4815: profile3.Dimensions.Constraint = False
4816: stepName = "profile3.Dimensions.AddLength"
4817: dimension8 = profile3.Dimensions.AddLength(line4)
4818: stepName = "profile3.Dimensions.AddLength"
4819: dimension9 = profile3.Dimensions.AddLength(line5)
4820: stepName = "profile3.End"
4821: validation10 = profile3.[End](12)
4822: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4823: stepName = "profile3.Visible"
4824: profile3.Visible = False
4825: stepName = "doc.SetGlobalParameter"
4826: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4827: stepName = "doc.SetGlobalParameter"
4828: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4829: stepName = "doc.SetGlobalParameter"
4830: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4831: stepName = "helpers.BodyVolume"
4832: volume11 = BodyVolume(doc)
4833: stepName = "doc.Models.AddBaseTab"
4834: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4835: stepName = "helpers.CheckFeature"
4836: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
            Case "S01b"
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
4876: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.0025)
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
            Case "S02a"
4888: stepName = "helpers.BasePlane"
4889: plane1 = BasePlane(doc, "XY")
4890: stepName = "doc.ProfileSets.Add"
4891: ps2 = doc.ProfileSets.Add()
4892: stepName = "ps2.Profiles.Add"
4893: profile3 = ps2.Profiles.Add(plane1)
4894: stepName = "profile3.Lines2d.AddBy2Points"
4895: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4896: stepName = "profile3.Lines2d.AddBy2Points"
4897: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4898: stepName = "profile3.Lines2d.AddBy2Points"
4899: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4900: stepName = "profile3.Lines2d.AddBy2Points"
4901: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4902: stepName = "profile3.Relations2d.AddKeypoint"
4903: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4904: stepName = "profile3.Relations2d.AddKeypoint"
4905: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4906: stepName = "profile3.Relations2d.AddKeypoint"
4907: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4908: stepName = "profile3.Relations2d.AddKeypoint"
4909: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4910: stepName = "profile3.Relations2d.AddFix"
4911: profile3.Relations2d.AddFix(line4)
4912: stepName = "profile3.Relations2d.AddFix"
4913: profile3.Relations2d.AddFix(line6)
4914: stepName = "profile3.Dimensions.Constraint"
4915: profile3.Dimensions.Constraint = False
4916: stepName = "profile3.Dimensions.AddLength"
4917: dimension8 = profile3.Dimensions.AddLength(line4)
4918: stepName = "profile3.Dimensions.AddLength"
4919: dimension9 = profile3.Dimensions.AddLength(line5)
4920: stepName = "profile3.End"
4921: validation10 = profile3.[End](12)
4922: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4923: stepName = "profile3.Visible"
4924: profile3.Visible = False
4925: stepName = "doc.SetGlobalParameter"
4926: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4927: stepName = "doc.SetGlobalParameter"
4928: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4929: stepName = "doc.SetGlobalParameter"
4930: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4931: stepName = "helpers.BodyVolume"
4932: volume11 = BodyVolume(doc)
4933: stepName = "doc.Models.AddBaseTab"
4934: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4935: stepName = "helpers.CheckFeature"
4936: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4937: stepName = "helpers.EdgeAt"
4938: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4939: stepName = "helpers.FlangeDiagnostic"
4940: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4941: stepName = "helpers.BodyVolume"
4942: volume15 = BodyVolume(doc)
4943: stepName = "model.MultiEdgeFlanges.Add"
4944: array81 = TypedArray("Object", New Object() {edge12})
4945: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array81, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4946: stepName = "helpers.CheckFeature"
4947: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02b"
4949: stepName = "helpers.BasePlane"
4950: plane1 = BasePlane(doc, "XY")
4951: stepName = "doc.ProfileSets.Add"
4952: ps2 = doc.ProfileSets.Add()
4953: stepName = "ps2.Profiles.Add"
4954: profile3 = ps2.Profiles.Add(plane1)
4955: stepName = "profile3.Lines2d.AddBy2Points"
4956: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4957: stepName = "profile3.Lines2d.AddBy2Points"
4958: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4959: stepName = "profile3.Lines2d.AddBy2Points"
4960: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4961: stepName = "profile3.Lines2d.AddBy2Points"
4962: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4963: stepName = "profile3.Relations2d.AddKeypoint"
4964: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4965: stepName = "profile3.Relations2d.AddKeypoint"
4966: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4967: stepName = "profile3.Relations2d.AddKeypoint"
4968: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4969: stepName = "profile3.Relations2d.AddKeypoint"
4970: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4971: stepName = "profile3.Relations2d.AddFix"
4972: profile3.Relations2d.AddFix(line4)
4973: stepName = "profile3.Relations2d.AddFix"
4974: profile3.Relations2d.AddFix(line6)
4975: stepName = "profile3.Dimensions.Constraint"
4976: profile3.Dimensions.Constraint = False
4977: stepName = "profile3.Dimensions.AddLength"
4978: dimension8 = profile3.Dimensions.AddLength(line4)
4979: stepName = "profile3.Dimensions.AddLength"
4980: dimension9 = profile3.Dimensions.AddLength(line5)
4981: stepName = "profile3.End"
4982: validation10 = profile3.[End](12)
4983: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4984: stepName = "profile3.Visible"
4985: profile3.Visible = False
4986: stepName = "doc.SetGlobalParameter"
4987: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4988: stepName = "doc.SetGlobalParameter"
4989: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4990: stepName = "doc.SetGlobalParameter"
4991: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4992: stepName = "helpers.BodyVolume"
4993: volume11 = BodyVolume(doc)
4994: stepName = "doc.Models.AddBaseTab"
4995: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4996: stepName = "helpers.CheckFeature"
4997: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4998: stepName = "helpers.EdgeAt"
4999: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5000: stepName = "helpers.FlangeDiagnostic"
5001: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.025, 0.001, 0.44, 1.5707963267948966)
5002: stepName = "helpers.BodyVolume"
5003: volume15 = BodyVolume(doc)
5004: stepName = "model.MultiEdgeFlanges.Add"
5005: array82 = TypedArray("Object", New Object() {edge12})
5006: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array82, 2, 0.025, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5007: stepName = "helpers.CheckFeature"
5008: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02c"
5010: stepName = "helpers.BasePlane"
5011: plane1 = BasePlane(doc, "XY")
5012: stepName = "doc.ProfileSets.Add"
5013: ps2 = doc.ProfileSets.Add()
5014: stepName = "ps2.Profiles.Add"
5015: profile3 = ps2.Profiles.Add(plane1)
5016: stepName = "profile3.Lines2d.AddBy2Points"
5017: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5018: stepName = "profile3.Lines2d.AddBy2Points"
5019: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5020: stepName = "profile3.Lines2d.AddBy2Points"
5021: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5022: stepName = "profile3.Lines2d.AddBy2Points"
5023: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5024: stepName = "profile3.Relations2d.AddKeypoint"
5025: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5026: stepName = "profile3.Relations2d.AddKeypoint"
5027: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5028: stepName = "profile3.Relations2d.AddKeypoint"
5029: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5030: stepName = "profile3.Relations2d.AddKeypoint"
5031: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5032: stepName = "profile3.Relations2d.AddFix"
5033: profile3.Relations2d.AddFix(line4)
5034: stepName = "profile3.Relations2d.AddFix"
5035: profile3.Relations2d.AddFix(line6)
5036: stepName = "profile3.Dimensions.Constraint"
5037: profile3.Dimensions.Constraint = False
5038: stepName = "profile3.Dimensions.AddLength"
5039: dimension8 = profile3.Dimensions.AddLength(line4)
5040: stepName = "profile3.Dimensions.AddLength"
5041: dimension9 = profile3.Dimensions.AddLength(line5)
5042: stepName = "profile3.End"
5043: validation10 = profile3.[End](12)
5044: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5045: stepName = "profile3.Visible"
5046: profile3.Visible = False
5047: stepName = "doc.SetGlobalParameter"
5048: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5049: stepName = "doc.SetGlobalParameter"
5050: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5051: stepName = "doc.SetGlobalParameter"
5052: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5053: stepName = "helpers.BodyVolume"
5054: volume11 = BodyVolume(doc)
5055: stepName = "doc.Models.AddBaseTab"
5056: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5057: stepName = "helpers.CheckFeature"
5058: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5059: stepName = "helpers.EdgeAt"
5060: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5061: stepName = "helpers.FlangeDiagnostic"
5062: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.0471975511965976)
5063: stepName = "helpers.BodyVolume"
5064: volume15 = BodyVolume(doc)
5065: stepName = "model.MultiEdgeFlanges.Add"
5066: array83 = TypedArray("Object", New Object() {edge12})
5067: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array83, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.0471975511965976, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5068: stepName = "helpers.CheckFeature"
5069: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02d"
5071: stepName = "helpers.BasePlane"
5072: plane1 = BasePlane(doc, "XY")
5073: stepName = "doc.ProfileSets.Add"
5074: ps2 = doc.ProfileSets.Add()
5075: stepName = "ps2.Profiles.Add"
5076: profile3 = ps2.Profiles.Add(plane1)
5077: stepName = "profile3.Lines2d.AddBy2Points"
5078: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5079: stepName = "profile3.Lines2d.AddBy2Points"
5080: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5081: stepName = "profile3.Lines2d.AddBy2Points"
5082: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5083: stepName = "profile3.Lines2d.AddBy2Points"
5084: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5085: stepName = "profile3.Relations2d.AddKeypoint"
5086: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5087: stepName = "profile3.Relations2d.AddKeypoint"
5088: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5089: stepName = "profile3.Relations2d.AddKeypoint"
5090: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5091: stepName = "profile3.Relations2d.AddKeypoint"
5092: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5093: stepName = "profile3.Relations2d.AddFix"
5094: profile3.Relations2d.AddFix(line4)
5095: stepName = "profile3.Relations2d.AddFix"
5096: profile3.Relations2d.AddFix(line6)
5097: stepName = "profile3.Dimensions.Constraint"
5098: profile3.Dimensions.Constraint = False
5099: stepName = "profile3.Dimensions.AddLength"
5100: dimension8 = profile3.Dimensions.AddLength(line4)
5101: stepName = "profile3.Dimensions.AddLength"
5102: dimension9 = profile3.Dimensions.AddLength(line5)
5103: stepName = "profile3.End"
5104: validation10 = profile3.[End](12)
5105: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5106: stepName = "profile3.Visible"
5107: profile3.Visible = False
5108: stepName = "doc.SetGlobalParameter"
5109: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5110: stepName = "doc.SetGlobalParameter"
5111: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5112: stepName = "doc.SetGlobalParameter"
5113: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5114: stepName = "helpers.BodyVolume"
5115: volume11 = BodyVolume(doc)
5116: stepName = "doc.Models.AddBaseTab"
5117: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5118: stepName = "helpers.CheckFeature"
5119: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5120: stepName = "helpers.EdgeAt"
5121: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5122: stepName = "helpers.FlangeDiagnostic"
5123: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5124: stepName = "helpers.BodyVolume"
5125: volume15 = BodyVolume(doc)
5126: stepName = "model.MultiEdgeFlanges.Add"
5127: array84 = TypedArray("Object", New Object() {edge12})
5128: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array84, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igInsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5129: stepName = "helpers.CheckFeature"
5130: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02e"
5132: stepName = "helpers.BasePlane"
5133: plane1 = BasePlane(doc, "XY")
5134: stepName = "doc.ProfileSets.Add"
5135: ps2 = doc.ProfileSets.Add()
5136: stepName = "ps2.Profiles.Add"
5137: profile3 = ps2.Profiles.Add(plane1)
5138: stepName = "profile3.Lines2d.AddBy2Points"
5139: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5140: stepName = "profile3.Lines2d.AddBy2Points"
5141: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5142: stepName = "profile3.Lines2d.AddBy2Points"
5143: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5144: stepName = "profile3.Lines2d.AddBy2Points"
5145: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5146: stepName = "profile3.Relations2d.AddKeypoint"
5147: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5148: stepName = "profile3.Relations2d.AddKeypoint"
5149: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5150: stepName = "profile3.Relations2d.AddKeypoint"
5151: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5152: stepName = "profile3.Relations2d.AddKeypoint"
5153: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5154: stepName = "profile3.Relations2d.AddFix"
5155: profile3.Relations2d.AddFix(line4)
5156: stepName = "profile3.Relations2d.AddFix"
5157: profile3.Relations2d.AddFix(line6)
5158: stepName = "profile3.Dimensions.Constraint"
5159: profile3.Dimensions.Constraint = False
5160: stepName = "profile3.Dimensions.AddLength"
5161: dimension8 = profile3.Dimensions.AddLength(line4)
5162: stepName = "profile3.Dimensions.AddLength"
5163: dimension9 = profile3.Dimensions.AddLength(line5)
5164: stepName = "profile3.End"
5165: validation10 = profile3.[End](12)
5166: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5167: stepName = "profile3.Visible"
5168: profile3.Visible = False
5169: stepName = "doc.SetGlobalParameter"
5170: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5171: stepName = "doc.SetGlobalParameter"
5172: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5173: stepName = "doc.SetGlobalParameter"
5174: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5175: stepName = "helpers.BodyVolume"
5176: volume11 = BodyVolume(doc)
5177: stepName = "doc.Models.AddBaseTab"
5178: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5179: stepName = "helpers.CheckFeature"
5180: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5181: stepName = "helpers.EdgeAt"
5182: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5183: stepName = "helpers.FlangeDiagnostic"
5184: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5185: stepName = "helpers.BodyVolume"
5186: volume15 = BodyVolume(doc)
5187: stepName = "model.MultiEdgeFlanges.Add"
5188: array85 = TypedArray("Object", New Object() {edge12})
5189: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array85, 2, 0.02, ApiConstant("FeaturePropertyConstants", "igOutside"), System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5190: stepName = "helpers.CheckFeature"
5191: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02f"
5193: stepName = "helpers.BasePlane"
5194: plane1 = BasePlane(doc, "XY")
5195: stepName = "doc.ProfileSets.Add"
5196: ps2 = doc.ProfileSets.Add()
5197: stepName = "ps2.Profiles.Add"
5198: profile3 = ps2.Profiles.Add(plane1)
5199: stepName = "profile3.Lines2d.AddBy2Points"
5200: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5201: stepName = "profile3.Lines2d.AddBy2Points"
5202: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5203: stepName = "profile3.Lines2d.AddBy2Points"
5204: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5205: stepName = "profile3.Lines2d.AddBy2Points"
5206: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5207: stepName = "profile3.Relations2d.AddKeypoint"
5208: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5209: stepName = "profile3.Relations2d.AddKeypoint"
5210: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5211: stepName = "profile3.Relations2d.AddKeypoint"
5212: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5213: stepName = "profile3.Relations2d.AddKeypoint"
5214: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5215: stepName = "profile3.Relations2d.AddFix"
5216: profile3.Relations2d.AddFix(line4)
5217: stepName = "profile3.Relations2d.AddFix"
5218: profile3.Relations2d.AddFix(line6)
5219: stepName = "profile3.Dimensions.Constraint"
5220: profile3.Dimensions.Constraint = False
5221: stepName = "profile3.Dimensions.AddLength"
5222: dimension8 = profile3.Dimensions.AddLength(line4)
5223: stepName = "profile3.Dimensions.AddLength"
5224: dimension9 = profile3.Dimensions.AddLength(line5)
5225: stepName = "profile3.End"
5226: validation10 = profile3.[End](12)
5227: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5228: stepName = "profile3.Visible"
5229: profile3.Visible = False
5230: stepName = "doc.SetGlobalParameter"
5231: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5232: stepName = "doc.SetGlobalParameter"
5233: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5234: stepName = "doc.SetGlobalParameter"
5235: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5236: stepName = "helpers.BodyVolume"
5237: volume11 = BodyVolume(doc)
5238: stepName = "doc.Models.AddBaseTab"
5239: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5240: stepName = "helpers.CheckFeature"
5241: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5242: stepName = "helpers.EdgeAt"
5243: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5244: stepName = "helpers.FlangeExtent"
5245: extent13 = FlangeExtent(edge12, "width")
5246: stepName = "helpers.FlangeWidth1"
5247: width114 = FlangeWidth1(edge12, "width", 0.02, 0.05)
5248: stepName = "helpers.FlangeWidth2"
5249: width215 = FlangeWidth2(edge12, "width", 0.02, 0.05)
5250: stepName = "helpers.FlangeDiagnostic"
5251: diagnostic16 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5252: stepName = "helpers.BodyVolume"
5253: volume18 = BodyVolume(doc)
5254: stepName = "model.MultiEdgeFlanges.Add"
5255: array86 = TypedArray("Object", New Object() {edge12})
5256: flange17 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array86, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, extent13, width114, width215, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5257: stepName = "helpers.CheckFeature"
5258: CheckFeature(doc, flange17, volume18, "add", "model.MultiEdgeFlanges.Add", False)
5259: stepName = "helpers.PartialFlange"
5260: PartialFlange(doc, model, 0.02, 0.05, -1.0)
            Case "S02g"
5262: stepName = "helpers.BasePlane"
5263: plane1 = BasePlane(doc, "XY")
5264: stepName = "doc.ProfileSets.Add"
5265: ps2 = doc.ProfileSets.Add()
5266: stepName = "ps2.Profiles.Add"
5267: profile3 = ps2.Profiles.Add(plane1)
5268: stepName = "profile3.Lines2d.AddBy2Points"
5269: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5270: stepName = "profile3.Lines2d.AddBy2Points"
5271: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5272: stepName = "profile3.Lines2d.AddBy2Points"
5273: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5274: stepName = "profile3.Lines2d.AddBy2Points"
5275: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5276: stepName = "profile3.Relations2d.AddKeypoint"
5277: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5278: stepName = "profile3.Relations2d.AddKeypoint"
5279: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5280: stepName = "profile3.Relations2d.AddKeypoint"
5281: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5282: stepName = "profile3.Relations2d.AddKeypoint"
5283: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5284: stepName = "profile3.Relations2d.AddFix"
5285: profile3.Relations2d.AddFix(line4)
5286: stepName = "profile3.Relations2d.AddFix"
5287: profile3.Relations2d.AddFix(line6)
5288: stepName = "profile3.Dimensions.Constraint"
5289: profile3.Dimensions.Constraint = False
5290: stepName = "profile3.Dimensions.AddLength"
5291: dimension8 = profile3.Dimensions.AddLength(line4)
5292: stepName = "profile3.Dimensions.AddLength"
5293: dimension9 = profile3.Dimensions.AddLength(line5)
5294: stepName = "profile3.End"
5295: validation10 = profile3.[End](12)
5296: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5297: stepName = "profile3.Visible"
5298: profile3.Visible = False
5299: stepName = "doc.SetGlobalParameter"
5300: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5301: stepName = "doc.SetGlobalParameter"
5302: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5303: stepName = "doc.SetGlobalParameter"
5304: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5305: stepName = "helpers.BodyVolume"
5306: volume11 = BodyVolume(doc)
5307: stepName = "doc.Models.AddBaseTab"
5308: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5309: stepName = "helpers.CheckFeature"
5310: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5311: stepName = "helpers.EdgeAt"
5312: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5313: stepName = "helpers.FlangeExtent"
5314: extent13 = FlangeExtent(edge12, "offset")
5315: stepName = "helpers.FlangeWidth1"
5316: width114 = FlangeWidth1(edge12, "offset", 0.01, 0.03)
5317: stepName = "helpers.FlangeWidth2"
5318: width215 = FlangeWidth2(edge12, "offset", 0.01, 0.03)
5319: stepName = "helpers.FlangeDiagnostic"
5320: diagnostic16 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5321: stepName = "helpers.BodyVolume"
5322: volume18 = BodyVolume(doc)
5323: stepName = "model.MultiEdgeFlanges.Add"
5324: array87 = TypedArray("Object", New Object() {edge12})
5325: flange17 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array87, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, extent13, width114, width215, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5326: stepName = "helpers.CheckFeature"
5327: CheckFeature(doc, flange17, volume18, "add", "model.MultiEdgeFlanges.Add", False)
5328: stepName = "helpers.PartialFlange"
5329: PartialFlange(doc, model, 0.01, -1.0, 0.03)
            Case "S02h"
5331: stepName = "helpers.BasePlane"
5332: plane1 = BasePlane(doc, "XY")
5333: stepName = "doc.ProfileSets.Add"
5334: ps2 = doc.ProfileSets.Add()
5335: stepName = "ps2.Profiles.Add"
5336: profile3 = ps2.Profiles.Add(plane1)
5337: stepName = "profile3.Lines2d.AddBy2Points"
5338: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5339: stepName = "profile3.Lines2d.AddBy2Points"
5340: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5341: stepName = "profile3.Lines2d.AddBy2Points"
5342: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5343: stepName = "profile3.Lines2d.AddBy2Points"
5344: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5345: stepName = "profile3.Relations2d.AddKeypoint"
5346: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5347: stepName = "profile3.Relations2d.AddKeypoint"
5348: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5349: stepName = "profile3.Relations2d.AddKeypoint"
5350: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5351: stepName = "profile3.Relations2d.AddKeypoint"
5352: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5353: stepName = "profile3.Relations2d.AddFix"
5354: profile3.Relations2d.AddFix(line4)
5355: stepName = "profile3.Relations2d.AddFix"
5356: profile3.Relations2d.AddFix(line6)
5357: stepName = "profile3.Dimensions.Constraint"
5358: profile3.Dimensions.Constraint = False
5359: stepName = "profile3.Dimensions.AddLength"
5360: dimension8 = profile3.Dimensions.AddLength(line4)
5361: stepName = "profile3.Dimensions.AddLength"
5362: dimension9 = profile3.Dimensions.AddLength(line5)
5363: stepName = "profile3.End"
5364: validation10 = profile3.[End](12)
5365: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5366: stepName = "profile3.Visible"
5367: profile3.Visible = False
5368: stepName = "doc.SetGlobalParameter"
5369: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5370: stepName = "doc.SetGlobalParameter"
5371: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5372: stepName = "doc.SetGlobalParameter"
5373: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5374: stepName = "helpers.BodyVolume"
5375: volume11 = BodyVolume(doc)
5376: stepName = "doc.Models.AddBaseTab"
5377: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5378: stepName = "helpers.CheckFeature"
5379: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5380: stepName = "helpers.EdgeAt"
5381: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5382: stepName = "helpers.FlangeDiagnostic"
5383: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5384: stepName = "helpers.BodyVolume"
5385: volume15 = BodyVolume(doc)
5386: stepName = "model.MultiEdgeFlanges.Add"
5387: array88 = TypedArray("Object", New Object() {edge12})
5388: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array88, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5389: stepName = "helpers.CheckFeature"
5390: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5391: stepName = "helpers.FlangeRelief"
5392: FlangeRelief(flange14, "default", -1.0, 0.001)
            Case "S03a"
5394: stepName = "helpers.BasePlane"
5395: plane1 = BasePlane(doc, "XY")
5396: stepName = "doc.ProfileSets.Add"
5397: ps2 = doc.ProfileSets.Add()
5398: stepName = "ps2.Profiles.Add"
5399: profile3 = ps2.Profiles.Add(plane1)
5400: stepName = "profile3.Lines2d.AddBy2Points"
5401: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5402: stepName = "profile3.Lines2d.AddBy2Points"
5403: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5404: stepName = "profile3.Lines2d.AddBy2Points"
5405: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5406: stepName = "profile3.Lines2d.AddBy2Points"
5407: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5408: stepName = "profile3.Relations2d.AddKeypoint"
5409: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5410: stepName = "profile3.Relations2d.AddKeypoint"
5411: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5412: stepName = "profile3.Relations2d.AddKeypoint"
5413: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5414: stepName = "profile3.Relations2d.AddKeypoint"
5415: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5416: stepName = "profile3.Relations2d.AddFix"
5417: profile3.Relations2d.AddFix(line4)
5418: stepName = "profile3.Relations2d.AddFix"
5419: profile3.Relations2d.AddFix(line6)
5420: stepName = "profile3.Dimensions.Constraint"
5421: profile3.Dimensions.Constraint = False
5422: stepName = "profile3.Dimensions.AddLength"
5423: dimension8 = profile3.Dimensions.AddLength(line4)
5424: stepName = "profile3.Dimensions.AddLength"
5425: dimension9 = profile3.Dimensions.AddLength(line5)
5426: stepName = "profile3.End"
5427: validation10 = profile3.[End](12)
5428: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5429: stepName = "profile3.Visible"
5430: profile3.Visible = False
5431: stepName = "doc.SetGlobalParameter"
5432: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5433: stepName = "doc.SetGlobalParameter"
5434: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5435: stepName = "doc.SetGlobalParameter"
5436: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5437: stepName = "helpers.BodyVolume"
5438: volume11 = BodyVolume(doc)
5439: stepName = "doc.Models.AddBaseTab"
5440: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5441: stepName = "helpers.CheckFeature"
5442: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5443: stepName = "helpers.BodyVolume"
5444: volume12 = BodyVolume(doc)
5445: stepName = "helpers.MultiFlange"
5446: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
5447: stepName = "helpers.CheckFeature"
5448: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03b"
5450: stepName = "helpers.BasePlane"
5451: plane1 = BasePlane(doc, "XY")
5452: stepName = "doc.ProfileSets.Add"
5453: ps2 = doc.ProfileSets.Add()
5454: stepName = "ps2.Profiles.Add"
5455: profile3 = ps2.Profiles.Add(plane1)
5456: stepName = "profile3.Lines2d.AddBy2Points"
5457: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5458: stepName = "profile3.Lines2d.AddBy2Points"
5459: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5460: stepName = "profile3.Lines2d.AddBy2Points"
5461: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5462: stepName = "profile3.Lines2d.AddBy2Points"
5463: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5464: stepName = "profile3.Relations2d.AddKeypoint"
5465: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5466: stepName = "profile3.Relations2d.AddKeypoint"
5467: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5468: stepName = "profile3.Relations2d.AddKeypoint"
5469: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5470: stepName = "profile3.Relations2d.AddKeypoint"
5471: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5472: stepName = "profile3.Relations2d.AddFix"
5473: profile3.Relations2d.AddFix(line4)
5474: stepName = "profile3.Relations2d.AddFix"
5475: profile3.Relations2d.AddFix(line6)
5476: stepName = "profile3.Dimensions.Constraint"
5477: profile3.Dimensions.Constraint = False
5478: stepName = "profile3.Dimensions.AddLength"
5479: dimension8 = profile3.Dimensions.AddLength(line4)
5480: stepName = "profile3.Dimensions.AddLength"
5481: dimension9 = profile3.Dimensions.AddLength(line5)
5482: stepName = "profile3.End"
5483: validation10 = profile3.[End](12)
5484: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5485: stepName = "profile3.Visible"
5486: profile3.Visible = False
5487: stepName = "doc.SetGlobalParameter"
5488: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5489: stepName = "doc.SetGlobalParameter"
5490: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5491: stepName = "doc.SetGlobalParameter"
5492: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5493: stepName = "helpers.BodyVolume"
5494: volume11 = BodyVolume(doc)
5495: stepName = "doc.Models.AddBaseTab"
5496: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5497: stepName = "helpers.CheckFeature"
5498: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5499: stepName = "helpers.BodyVolume"
5500: volume12 = BodyVolume(doc)
5501: stepName = "helpers.MultiFlange"
5502: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""square"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
5503: stepName = "helpers.CheckFeature"
5504: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03c"
5506: stepName = "helpers.BasePlane"
5507: plane1 = BasePlane(doc, "XY")
5508: stepName = "doc.ProfileSets.Add"
5509: ps2 = doc.ProfileSets.Add()
5510: stepName = "ps2.Profiles.Add"
5511: profile3 = ps2.Profiles.Add(plane1)
5512: stepName = "profile3.Lines2d.AddBy2Points"
5513: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5514: stepName = "profile3.Lines2d.AddBy2Points"
5515: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5516: stepName = "profile3.Lines2d.AddBy2Points"
5517: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5518: stepName = "profile3.Lines2d.AddBy2Points"
5519: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5520: stepName = "profile3.Relations2d.AddKeypoint"
5521: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5522: stepName = "profile3.Relations2d.AddKeypoint"
5523: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5524: stepName = "profile3.Relations2d.AddKeypoint"
5525: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5526: stepName = "profile3.Relations2d.AddKeypoint"
5527: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5528: stepName = "profile3.Relations2d.AddFix"
5529: profile3.Relations2d.AddFix(line4)
5530: stepName = "profile3.Relations2d.AddFix"
5531: profile3.Relations2d.AddFix(line6)
5532: stepName = "profile3.Dimensions.Constraint"
5533: profile3.Dimensions.Constraint = False
5534: stepName = "profile3.Dimensions.AddLength"
5535: dimension8 = profile3.Dimensions.AddLength(line4)
5536: stepName = "profile3.Dimensions.AddLength"
5537: dimension9 = profile3.Dimensions.AddLength(line5)
5538: stepName = "profile3.End"
5539: validation10 = profile3.[End](12)
5540: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5541: stepName = "profile3.Visible"
5542: profile3.Visible = False
5543: stepName = "doc.SetGlobalParameter"
5544: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5545: stepName = "doc.SetGlobalParameter"
5546: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5547: stepName = "doc.SetGlobalParameter"
5548: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5549: stepName = "helpers.BodyVolume"
5550: volume11 = BodyVolume(doc)
5551: stepName = "doc.Models.AddBaseTab"
5552: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5553: stepName = "helpers.CheckFeature"
5554: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5555: stepName = "helpers.BodyVolume"
5556: volume12 = BodyVolume(doc)
5557: stepName = "helpers.MultiFlange"
5558: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""tear"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
5559: stepName = "helpers.CheckFeature"
5560: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03d"
5562: stepName = "helpers.BasePlane"
5563: plane1 = BasePlane(doc, "XY")
5564: stepName = "doc.ProfileSets.Add"
5565: ps2 = doc.ProfileSets.Add()
5566: stepName = "ps2.Profiles.Add"
5567: profile3 = ps2.Profiles.Add(plane1)
5568: stepName = "profile3.Lines2d.AddBy2Points"
5569: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5570: stepName = "profile3.Lines2d.AddBy2Points"
5571: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5572: stepName = "profile3.Lines2d.AddBy2Points"
5573: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5574: stepName = "profile3.Lines2d.AddBy2Points"
5575: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5576: stepName = "profile3.Relations2d.AddKeypoint"
5577: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5578: stepName = "profile3.Relations2d.AddKeypoint"
5579: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5580: stepName = "profile3.Relations2d.AddKeypoint"
5581: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5582: stepName = "profile3.Relations2d.AddKeypoint"
5583: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5584: stepName = "profile3.Relations2d.AddFix"
5585: profile3.Relations2d.AddFix(line4)
5586: stepName = "profile3.Relations2d.AddFix"
5587: profile3.Relations2d.AddFix(line6)
5588: stepName = "profile3.Dimensions.Constraint"
5589: profile3.Dimensions.Constraint = False
5590: stepName = "profile3.Dimensions.AddLength"
5591: dimension8 = profile3.Dimensions.AddLength(line4)
5592: stepName = "profile3.Dimensions.AddLength"
5593: dimension9 = profile3.Dimensions.AddLength(line5)
5594: stepName = "profile3.End"
5595: validation10 = profile3.[End](12)
5596: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5597: stepName = "profile3.Visible"
5598: profile3.Visible = False
5599: stepName = "doc.SetGlobalParameter"
5600: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5601: stepName = "doc.SetGlobalParameter"
5602: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5603: stepName = "doc.SetGlobalParameter"
5604: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5605: stepName = "helpers.BodyVolume"
5606: volume11 = BodyVolume(doc)
5607: stepName = "doc.Models.AddBaseTab"
5608: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5609: stepName = "helpers.CheckFeature"
5610: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5611: stepName = "helpers.BodyVolume"
5612: volume12 = BodyVolume(doc)
5613: stepName = "helpers.MultiFlange"
5614: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":5,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
5615: stepName = "helpers.CheckFeature"
5616: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03e"
5618: stepName = "helpers.BasePlane"
5619: plane1 = BasePlane(doc, "XY")
5620: stepName = "doc.ProfileSets.Add"
5621: ps2 = doc.ProfileSets.Add()
5622: stepName = "ps2.Profiles.Add"
5623: profile3 = ps2.Profiles.Add(plane1)
5624: stepName = "profile3.Lines2d.AddBy2Points"
5625: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5626: stepName = "profile3.Lines2d.AddBy2Points"
5627: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5628: stepName = "profile3.Lines2d.AddBy2Points"
5629: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5630: stepName = "profile3.Lines2d.AddBy2Points"
5631: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5632: stepName = "profile3.Relations2d.AddKeypoint"
5633: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5634: stepName = "profile3.Relations2d.AddKeypoint"
5635: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5636: stepName = "profile3.Relations2d.AddKeypoint"
5637: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5638: stepName = "profile3.Relations2d.AddKeypoint"
5639: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5640: stepName = "profile3.Relations2d.AddFix"
5641: profile3.Relations2d.AddFix(line4)
5642: stepName = "profile3.Relations2d.AddFix"
5643: profile3.Relations2d.AddFix(line6)
5644: stepName = "profile3.Dimensions.Constraint"
5645: profile3.Dimensions.Constraint = False
5646: stepName = "profile3.Dimensions.AddLength"
5647: dimension8 = profile3.Dimensions.AddLength(line4)
5648: stepName = "profile3.Dimensions.AddLength"
5649: dimension9 = profile3.Dimensions.AddLength(line5)
5650: stepName = "profile3.End"
5651: validation10 = profile3.[End](12)
5652: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5653: stepName = "profile3.Visible"
5654: profile3.Visible = False
5655: stepName = "doc.SetGlobalParameter"
5656: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5657: stepName = "doc.SetGlobalParameter"
5658: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5659: stepName = "doc.SetGlobalParameter"
5660: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5661: stepName = "helpers.BodyVolume"
5662: volume11 = BodyVolume(doc)
5663: stepName = "doc.Models.AddBaseTab"
5664: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5665: stepName = "helpers.CheckFeature"
5666: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5667: stepName = "helpers.BodyVolume"
5668: volume12 = BodyVolume(doc)
5669: stepName = "helpers.MultiFlange"
5670: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.8}", 0.002, 0.001, 0.44)
5671: stepName = "helpers.CheckFeature"
5672: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S04a"
5674: stepName = "helpers.BasePlane"
5675: plane1 = BasePlane(doc, "XY")
5676: stepName = "doc.ProfileSets.Add"
5677: ps2 = doc.ProfileSets.Add()
5678: stepName = "ps2.Profiles.Add"
5679: profile3 = ps2.Profiles.Add(plane1)
5680: stepName = "profile3.Lines2d.AddBy2Points"
5681: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5682: stepName = "profile3.Lines2d.AddBy2Points"
5683: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5684: stepName = "profile3.Lines2d.AddBy2Points"
5685: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5686: stepName = "profile3.Lines2d.AddBy2Points"
5687: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5688: stepName = "profile3.Relations2d.AddKeypoint"
5689: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5690: stepName = "profile3.Relations2d.AddKeypoint"
5691: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5692: stepName = "profile3.Relations2d.AddKeypoint"
5693: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5694: stepName = "profile3.Relations2d.AddKeypoint"
5695: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5696: stepName = "profile3.Relations2d.AddFix"
5697: profile3.Relations2d.AddFix(line4)
5698: stepName = "profile3.Relations2d.AddFix"
5699: profile3.Relations2d.AddFix(line6)
5700: stepName = "profile3.Dimensions.Constraint"
5701: profile3.Dimensions.Constraint = False
5702: stepName = "profile3.Dimensions.AddLength"
5703: dimension8 = profile3.Dimensions.AddLength(line4)
5704: stepName = "profile3.Dimensions.AddLength"
5705: dimension9 = profile3.Dimensions.AddLength(line5)
5706: stepName = "profile3.End"
5707: validation10 = profile3.[End](12)
5708: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5709: stepName = "profile3.Visible"
5710: profile3.Visible = False
5711: stepName = "doc.SetGlobalParameter"
5712: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5713: stepName = "doc.SetGlobalParameter"
5714: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5715: stepName = "doc.SetGlobalParameter"
5716: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5717: stepName = "helpers.BodyVolume"
5718: volume11 = BodyVolume(doc)
5719: stepName = "doc.Models.AddBaseTab"
5720: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5721: stepName = "helpers.CheckFeature"
5722: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5723: stepName = "helpers.EdgeAt"
5724: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5725: stepName = "helpers.FlangeDiagnostic"
5726: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5727: stepName = "helpers.BodyVolume"
5728: volume15 = BodyVolume(doc)
5729: stepName = "model.MultiEdgeFlanges.Add"
5730: array89 = TypedArray("Object", New Object() {edge12})
5731: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array89, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5732: stepName = "helpers.CheckFeature"
5733: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5734: stepName = "helpers.BodyVolume"
5735: volume16 = BodyVolume(doc)
5736: stepName = "helpers.MakeHem"
5737: hem17 = MakeHem(doc, model, "single", "-Y", 0.001, 0.008, 0.002, 0.44)
5738: stepName = "helpers.CheckFeature"
5739: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04b"
5741: stepName = "helpers.BasePlane"
5742: plane1 = BasePlane(doc, "XY")
5743: stepName = "doc.ProfileSets.Add"
5744: ps2 = doc.ProfileSets.Add()
5745: stepName = "ps2.Profiles.Add"
5746: profile3 = ps2.Profiles.Add(plane1)
5747: stepName = "profile3.Lines2d.AddBy2Points"
5748: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5749: stepName = "profile3.Lines2d.AddBy2Points"
5750: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5751: stepName = "profile3.Lines2d.AddBy2Points"
5752: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5753: stepName = "profile3.Lines2d.AddBy2Points"
5754: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5755: stepName = "profile3.Relations2d.AddKeypoint"
5756: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5757: stepName = "profile3.Relations2d.AddKeypoint"
5758: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5759: stepName = "profile3.Relations2d.AddKeypoint"
5760: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5761: stepName = "profile3.Relations2d.AddKeypoint"
5762: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5763: stepName = "profile3.Relations2d.AddFix"
5764: profile3.Relations2d.AddFix(line4)
5765: stepName = "profile3.Relations2d.AddFix"
5766: profile3.Relations2d.AddFix(line6)
5767: stepName = "profile3.Dimensions.Constraint"
5768: profile3.Dimensions.Constraint = False
5769: stepName = "profile3.Dimensions.AddLength"
5770: dimension8 = profile3.Dimensions.AddLength(line4)
5771: stepName = "profile3.Dimensions.AddLength"
5772: dimension9 = profile3.Dimensions.AddLength(line5)
5773: stepName = "profile3.End"
5774: validation10 = profile3.[End](12)
5775: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5776: stepName = "profile3.Visible"
5777: profile3.Visible = False
5778: stepName = "doc.SetGlobalParameter"
5779: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5780: stepName = "doc.SetGlobalParameter"
5781: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5782: stepName = "doc.SetGlobalParameter"
5783: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5784: stepName = "helpers.BodyVolume"
5785: volume11 = BodyVolume(doc)
5786: stepName = "doc.Models.AddBaseTab"
5787: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5788: stepName = "helpers.CheckFeature"
5789: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5790: stepName = "helpers.EdgeAt"
5791: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5792: stepName = "helpers.FlangeDiagnostic"
5793: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5794: stepName = "helpers.BodyVolume"
5795: volume15 = BodyVolume(doc)
5796: stepName = "model.MultiEdgeFlanges.Add"
5797: array90 = TypedArray("Object", New Object() {edge12})
5798: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array90, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5799: stepName = "helpers.CheckFeature"
5800: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5801: stepName = "helpers.BodyVolume"
5802: volume16 = BodyVolume(doc)
5803: stepName = "helpers.MakeHem"
5804: hem17 = MakeHem(doc, model, "single", "-Y", 0.0015, 0.008, 0.002, 0.44)
5805: stepName = "helpers.CheckFeature"
5806: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04c"
5808: stepName = "helpers.BasePlane"
5809: plane1 = BasePlane(doc, "XY")
5810: stepName = "doc.ProfileSets.Add"
5811: ps2 = doc.ProfileSets.Add()
5812: stepName = "ps2.Profiles.Add"
5813: profile3 = ps2.Profiles.Add(plane1)
5814: stepName = "profile3.Lines2d.AddBy2Points"
5815: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5816: stepName = "profile3.Lines2d.AddBy2Points"
5817: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5818: stepName = "profile3.Lines2d.AddBy2Points"
5819: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5820: stepName = "profile3.Lines2d.AddBy2Points"
5821: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5822: stepName = "profile3.Relations2d.AddKeypoint"
5823: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5824: stepName = "profile3.Relations2d.AddKeypoint"
5825: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5826: stepName = "profile3.Relations2d.AddKeypoint"
5827: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5828: stepName = "profile3.Relations2d.AddKeypoint"
5829: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5830: stepName = "profile3.Relations2d.AddFix"
5831: profile3.Relations2d.AddFix(line4)
5832: stepName = "profile3.Relations2d.AddFix"
5833: profile3.Relations2d.AddFix(line6)
5834: stepName = "profile3.Dimensions.Constraint"
5835: profile3.Dimensions.Constraint = False
5836: stepName = "profile3.Dimensions.AddLength"
5837: dimension8 = profile3.Dimensions.AddLength(line4)
5838: stepName = "profile3.Dimensions.AddLength"
5839: dimension9 = profile3.Dimensions.AddLength(line5)
5840: stepName = "profile3.End"
5841: validation10 = profile3.[End](12)
5842: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5843: stepName = "profile3.Visible"
5844: profile3.Visible = False
5845: stepName = "doc.SetGlobalParameter"
5846: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5847: stepName = "doc.SetGlobalParameter"
5848: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5849: stepName = "doc.SetGlobalParameter"
5850: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5851: stepName = "helpers.BodyVolume"
5852: volume11 = BodyVolume(doc)
5853: stepName = "doc.Models.AddBaseTab"
5854: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5855: stepName = "helpers.CheckFeature"
5856: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5857: stepName = "helpers.EdgeAt"
5858: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5859: stepName = "helpers.FlangeDiagnostic"
5860: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5861: stepName = "helpers.BodyVolume"
5862: volume15 = BodyVolume(doc)
5863: stepName = "model.MultiEdgeFlanges.Add"
5864: array91 = TypedArray("Object", New Object() {edge12})
5865: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array91, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5866: stepName = "helpers.CheckFeature"
5867: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5868: stepName = "helpers.BodyVolume"
5869: volume16 = BodyVolume(doc)
5870: stepName = "helpers.MakeHem"
5871: hem17 = MakeHem(doc, model, "double", "-Y", -1.0, -1.0, 0.002, 0.44)
5872: stepName = "helpers.CheckFeature"
5873: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04d"
5875: stepName = "helpers.BasePlane"
5876: plane1 = BasePlane(doc, "XY")
5877: stepName = "doc.ProfileSets.Add"
5878: ps2 = doc.ProfileSets.Add()
5879: stepName = "ps2.Profiles.Add"
5880: profile3 = ps2.Profiles.Add(plane1)
5881: stepName = "profile3.Lines2d.AddBy2Points"
5882: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5883: stepName = "profile3.Lines2d.AddBy2Points"
5884: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5885: stepName = "profile3.Lines2d.AddBy2Points"
5886: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5887: stepName = "profile3.Lines2d.AddBy2Points"
5888: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5889: stepName = "profile3.Relations2d.AddKeypoint"
5890: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5891: stepName = "profile3.Relations2d.AddKeypoint"
5892: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5893: stepName = "profile3.Relations2d.AddKeypoint"
5894: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5895: stepName = "profile3.Relations2d.AddKeypoint"
5896: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5897: stepName = "profile3.Relations2d.AddFix"
5898: profile3.Relations2d.AddFix(line4)
5899: stepName = "profile3.Relations2d.AddFix"
5900: profile3.Relations2d.AddFix(line6)
5901: stepName = "profile3.Dimensions.Constraint"
5902: profile3.Dimensions.Constraint = False
5903: stepName = "profile3.Dimensions.AddLength"
5904: dimension8 = profile3.Dimensions.AddLength(line4)
5905: stepName = "profile3.Dimensions.AddLength"
5906: dimension9 = profile3.Dimensions.AddLength(line5)
5907: stepName = "profile3.End"
5908: validation10 = profile3.[End](12)
5909: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5910: stepName = "profile3.Visible"
5911: profile3.Visible = False
5912: stepName = "doc.SetGlobalParameter"
5913: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5914: stepName = "doc.SetGlobalParameter"
5915: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5916: stepName = "doc.SetGlobalParameter"
5917: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5918: stepName = "helpers.BodyVolume"
5919: volume11 = BodyVolume(doc)
5920: stepName = "doc.Models.AddBaseTab"
5921: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5922: stepName = "helpers.CheckFeature"
5923: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5924: stepName = "helpers.EdgeAt"
5925: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5926: stepName = "helpers.FlangeDiagnostic"
5927: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5928: stepName = "helpers.BodyVolume"
5929: volume15 = BodyVolume(doc)
5930: stepName = "model.MultiEdgeFlanges.Add"
5931: array92 = TypedArray("Object", New Object() {edge12})
5932: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array92, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5933: stepName = "helpers.CheckFeature"
5934: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5935: stepName = "helpers.BodyVolume"
5936: volume16 = BodyVolume(doc)
5937: stepName = "helpers.MakeHem"
5938: hem17 = MakeHem(doc, model, "teardrop", "-Y", -1.0, -1.0, 0.002, 0.44)
5939: stepName = "helpers.CheckFeature"
5940: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04e"
5942: stepName = "helpers.BasePlane"
5943: plane1 = BasePlane(doc, "XY")
5944: stepName = "doc.ProfileSets.Add"
5945: ps2 = doc.ProfileSets.Add()
5946: stepName = "ps2.Profiles.Add"
5947: profile3 = ps2.Profiles.Add(plane1)
5948: stepName = "profile3.Lines2d.AddBy2Points"
5949: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5950: stepName = "profile3.Lines2d.AddBy2Points"
5951: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5952: stepName = "profile3.Lines2d.AddBy2Points"
5953: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5954: stepName = "profile3.Lines2d.AddBy2Points"
5955: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5956: stepName = "profile3.Relations2d.AddKeypoint"
5957: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5958: stepName = "profile3.Relations2d.AddKeypoint"
5959: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5960: stepName = "profile3.Relations2d.AddKeypoint"
5961: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5962: stepName = "profile3.Relations2d.AddKeypoint"
5963: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5964: stepName = "profile3.Relations2d.AddFix"
5965: profile3.Relations2d.AddFix(line4)
5966: stepName = "profile3.Relations2d.AddFix"
5967: profile3.Relations2d.AddFix(line6)
5968: stepName = "profile3.Dimensions.Constraint"
5969: profile3.Dimensions.Constraint = False
5970: stepName = "profile3.Dimensions.AddLength"
5971: dimension8 = profile3.Dimensions.AddLength(line4)
5972: stepName = "profile3.Dimensions.AddLength"
5973: dimension9 = profile3.Dimensions.AddLength(line5)
5974: stepName = "profile3.End"
5975: validation10 = profile3.[End](12)
5976: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5977: stepName = "profile3.Visible"
5978: profile3.Visible = False
5979: stepName = "doc.SetGlobalParameter"
5980: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5981: stepName = "doc.SetGlobalParameter"
5982: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5983: stepName = "doc.SetGlobalParameter"
5984: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5985: stepName = "helpers.BodyVolume"
5986: volume11 = BodyVolume(doc)
5987: stepName = "doc.Models.AddBaseTab"
5988: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5989: stepName = "helpers.CheckFeature"
5990: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5991: stepName = "helpers.EdgeAt"
5992: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5993: stepName = "helpers.FlangeDiagnostic"
5994: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5995: stepName = "helpers.BodyVolume"
5996: volume15 = BodyVolume(doc)
5997: stepName = "model.MultiEdgeFlanges.Add"
5998: array93 = TypedArray("Object", New Object() {edge12})
5999: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array93, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6000: stepName = "helpers.CheckFeature"
6001: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6002: stepName = "helpers.BodyVolume"
6003: volume16 = BodyVolume(doc)
6004: stepName = "helpers.MakeHem"
6005: hem17 = MakeHem(doc, model, "rolled", "-Y", -1.0, -1.0, 0.002, 0.44)
6006: stepName = "helpers.CheckFeature"
6007: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04f"
6009: stepName = "helpers.BasePlane"
6010: plane1 = BasePlane(doc, "XY")
6011: stepName = "doc.ProfileSets.Add"
6012: ps2 = doc.ProfileSets.Add()
6013: stepName = "ps2.Profiles.Add"
6014: profile3 = ps2.Profiles.Add(plane1)
6015: stepName = "profile3.Lines2d.AddBy2Points"
6016: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6017: stepName = "profile3.Lines2d.AddBy2Points"
6018: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6019: stepName = "profile3.Lines2d.AddBy2Points"
6020: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6021: stepName = "profile3.Lines2d.AddBy2Points"
6022: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6023: stepName = "profile3.Relations2d.AddKeypoint"
6024: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6025: stepName = "profile3.Relations2d.AddKeypoint"
6026: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6027: stepName = "profile3.Relations2d.AddKeypoint"
6028: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6029: stepName = "profile3.Relations2d.AddKeypoint"
6030: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6031: stepName = "profile3.Relations2d.AddFix"
6032: profile3.Relations2d.AddFix(line4)
6033: stepName = "profile3.Relations2d.AddFix"
6034: profile3.Relations2d.AddFix(line6)
6035: stepName = "profile3.Dimensions.Constraint"
6036: profile3.Dimensions.Constraint = False
6037: stepName = "profile3.Dimensions.AddLength"
6038: dimension8 = profile3.Dimensions.AddLength(line4)
6039: stepName = "profile3.Dimensions.AddLength"
6040: dimension9 = profile3.Dimensions.AddLength(line5)
6041: stepName = "profile3.End"
6042: validation10 = profile3.[End](12)
6043: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6044: stepName = "profile3.Visible"
6045: profile3.Visible = False
6046: stepName = "doc.SetGlobalParameter"
6047: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6048: stepName = "doc.SetGlobalParameter"
6049: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6050: stepName = "doc.SetGlobalParameter"
6051: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6052: stepName = "helpers.BodyVolume"
6053: volume11 = BodyVolume(doc)
6054: stepName = "doc.Models.AddBaseTab"
6055: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6056: stepName = "helpers.CheckFeature"
6057: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6058: stepName = "helpers.EdgeAt"
6059: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6060: stepName = "helpers.FlangeDiagnostic"
6061: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6062: stepName = "helpers.BodyVolume"
6063: volume15 = BodyVolume(doc)
6064: stepName = "model.MultiEdgeFlanges.Add"
6065: array94 = TypedArray("Object", New Object() {edge12})
6066: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array94, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6067: stepName = "helpers.CheckFeature"
6068: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6069: stepName = "helpers.BodyVolume"
6070: volume16 = BodyVolume(doc)
6071: stepName = "helpers.MakeHem"
6072: hem17 = MakeHem(doc, model, "single", "+Y", 0.001, 0.008, 0.002, 0.44)
6073: stepName = "helpers.CheckFeature"
6074: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04g"
6076: stepName = "helpers.BasePlane"
6077: plane1 = BasePlane(doc, "XY")
6078: stepName = "doc.ProfileSets.Add"
6079: ps2 = doc.ProfileSets.Add()
6080: stepName = "ps2.Profiles.Add"
6081: profile3 = ps2.Profiles.Add(plane1)
6082: stepName = "profile3.Lines2d.AddBy2Points"
6083: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6084: stepName = "profile3.Lines2d.AddBy2Points"
6085: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6086: stepName = "profile3.Lines2d.AddBy2Points"
6087: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6088: stepName = "profile3.Lines2d.AddBy2Points"
6089: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6090: stepName = "profile3.Relations2d.AddKeypoint"
6091: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6092: stepName = "profile3.Relations2d.AddKeypoint"
6093: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6094: stepName = "profile3.Relations2d.AddKeypoint"
6095: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6096: stepName = "profile3.Relations2d.AddKeypoint"
6097: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6098: stepName = "profile3.Relations2d.AddFix"
6099: profile3.Relations2d.AddFix(line4)
6100: stepName = "profile3.Relations2d.AddFix"
6101: profile3.Relations2d.AddFix(line6)
6102: stepName = "profile3.Dimensions.Constraint"
6103: profile3.Dimensions.Constraint = False
6104: stepName = "profile3.Dimensions.AddLength"
6105: dimension8 = profile3.Dimensions.AddLength(line4)
6106: stepName = "profile3.Dimensions.AddLength"
6107: dimension9 = profile3.Dimensions.AddLength(line5)
6108: stepName = "profile3.End"
6109: validation10 = profile3.[End](12)
6110: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6111: stepName = "profile3.Visible"
6112: profile3.Visible = False
6113: stepName = "doc.SetGlobalParameter"
6114: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6115: stepName = "doc.SetGlobalParameter"
6116: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6117: stepName = "doc.SetGlobalParameter"
6118: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6119: stepName = "helpers.BodyVolume"
6120: volume11 = BodyVolume(doc)
6121: stepName = "doc.Models.AddBaseTab"
6122: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6123: stepName = "helpers.CheckFeature"
6124: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6125: stepName = "helpers.EdgeAt"
6126: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6127: stepName = "helpers.FlangeDiagnostic"
6128: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6129: stepName = "helpers.BodyVolume"
6130: volume15 = BodyVolume(doc)
6131: stepName = "model.MultiEdgeFlanges.Add"
6132: array95 = TypedArray("Object", New Object() {edge12})
6133: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array95, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6134: stepName = "helpers.CheckFeature"
6135: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6136: stepName = "helpers.BodyVolume"
6137: volume16 = BodyVolume(doc)
6138: stepName = "helpers.MakeHem"
6139: hem17 = MakeHem(doc, model, "single", "-Y", 0.001, 0.012, 0.002, 0.44)
6140: stepName = "helpers.CheckFeature"
6141: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S05a"
6143: stepName = "helpers.BasePlane"
6144: plane1 = BasePlane(doc, "XY")
6145: stepName = "doc.ProfileSets.Add"
6146: ps2 = doc.ProfileSets.Add()
6147: stepName = "ps2.Profiles.Add"
6148: profile3 = ps2.Profiles.Add(plane1)
6149: stepName = "profile3.Lines2d.AddBy2Points"
6150: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6151: stepName = "profile3.Lines2d.AddBy2Points"
6152: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6153: stepName = "profile3.Lines2d.AddBy2Points"
6154: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6155: stepName = "profile3.Lines2d.AddBy2Points"
6156: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6157: stepName = "profile3.Relations2d.AddKeypoint"
6158: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6159: stepName = "profile3.Relations2d.AddKeypoint"
6160: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6161: stepName = "profile3.Relations2d.AddKeypoint"
6162: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6163: stepName = "profile3.Relations2d.AddKeypoint"
6164: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6165: stepName = "profile3.Relations2d.AddFix"
6166: profile3.Relations2d.AddFix(line4)
6167: stepName = "profile3.Relations2d.AddFix"
6168: profile3.Relations2d.AddFix(line6)
6169: stepName = "profile3.Dimensions.Constraint"
6170: profile3.Dimensions.Constraint = False
6171: stepName = "profile3.Dimensions.AddLength"
6172: dimension8 = profile3.Dimensions.AddLength(line4)
6173: stepName = "profile3.Dimensions.AddLength"
6174: dimension9 = profile3.Dimensions.AddLength(line5)
6175: stepName = "profile3.End"
6176: validation10 = profile3.[End](12)
6177: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6178: stepName = "profile3.Visible"
6179: profile3.Visible = False
6180: stepName = "doc.SetGlobalParameter"
6181: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6182: stepName = "doc.SetGlobalParameter"
6183: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6184: stepName = "doc.SetGlobalParameter"
6185: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6186: stepName = "helpers.BodyVolume"
6187: volume11 = BodyVolume(doc)
6188: stepName = "doc.Models.AddBaseTab"
6189: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6190: stepName = "helpers.CheckFeature"
6191: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6192: stepName = "helpers.BodyVolume"
6193: volume12 = BodyVolume(doc)
6194: stepName = "helpers.MultiFlange"
6195: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6196: stepName = "helpers.CheckFeature"
6197: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
6198: stepName = "helpers.MakeFlatPattern"
6199: MakeFlatPattern(doc, model)
            Case "S06a"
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
6250: stepName = "helpers.EdgeAt"
6251: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6252: stepName = "helpers.FlangeDiagnostic"
6253: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6254: stepName = "helpers.BodyVolume"
6255: volume15 = BodyVolume(doc)
6256: stepName = "model.MultiEdgeFlanges.Add"
6257: array96 = TypedArray("Object", New Object() {edge12})
6258: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array96, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), ApiConstant("FlangeFeatureConstants", "seFlangeBendReliefRound"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6259: stepName = "helpers.CheckFeature"
6260: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6261: stepName = "helpers.FlangeRelief"
6262: FlangeRelief(flange14, "round", 0.003, -1.0)
            Case "S06b"
6264: stepName = "helpers.BasePlane"
6265: plane1 = BasePlane(doc, "XY")
6266: stepName = "doc.ProfileSets.Add"
6267: ps2 = doc.ProfileSets.Add()
6268: stepName = "ps2.Profiles.Add"
6269: profile3 = ps2.Profiles.Add(plane1)
6270: stepName = "profile3.Lines2d.AddBy2Points"
6271: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6272: stepName = "profile3.Lines2d.AddBy2Points"
6273: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6274: stepName = "profile3.Lines2d.AddBy2Points"
6275: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6276: stepName = "profile3.Lines2d.AddBy2Points"
6277: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6278: stepName = "profile3.Relations2d.AddKeypoint"
6279: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6280: stepName = "profile3.Relations2d.AddKeypoint"
6281: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6282: stepName = "profile3.Relations2d.AddKeypoint"
6283: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6284: stepName = "profile3.Relations2d.AddKeypoint"
6285: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6286: stepName = "profile3.Relations2d.AddFix"
6287: profile3.Relations2d.AddFix(line4)
6288: stepName = "profile3.Relations2d.AddFix"
6289: profile3.Relations2d.AddFix(line6)
6290: stepName = "profile3.Dimensions.Constraint"
6291: profile3.Dimensions.Constraint = False
6292: stepName = "profile3.Dimensions.AddLength"
6293: dimension8 = profile3.Dimensions.AddLength(line4)
6294: stepName = "profile3.Dimensions.AddLength"
6295: dimension9 = profile3.Dimensions.AddLength(line5)
6296: stepName = "profile3.End"
6297: validation10 = profile3.[End](12)
6298: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6299: stepName = "profile3.Visible"
6300: profile3.Visible = False
6301: stepName = "doc.SetGlobalParameter"
6302: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6303: stepName = "doc.SetGlobalParameter"
6304: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6305: stepName = "doc.SetGlobalParameter"
6306: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6307: stepName = "helpers.BodyVolume"
6308: volume11 = BodyVolume(doc)
6309: stepName = "doc.Models.AddBaseTab"
6310: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6311: stepName = "helpers.CheckFeature"
6312: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6313: stepName = "helpers.EdgeAt"
6314: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6315: stepName = "helpers.FlangeDiagnostic"
6316: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6317: stepName = "helpers.BodyVolume"
6318: volume15 = BodyVolume(doc)
6319: stepName = "model.MultiEdgeFlanges.Add"
6320: array97 = TypedArray("Object", New Object() {edge12})
6321: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array97, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6322: stepName = "helpers.CheckFeature"
6323: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6324: stepName = "helpers.FlangeRelief"
6325: FlangeRelief(flange14, "straight", 0.003, -1.0)
            Case "S06c"
6327: stepName = "helpers.BasePlane"
6328: plane1 = BasePlane(doc, "XY")
6329: stepName = "doc.ProfileSets.Add"
6330: ps2 = doc.ProfileSets.Add()
6331: stepName = "ps2.Profiles.Add"
6332: profile3 = ps2.Profiles.Add(plane1)
6333: stepName = "profile3.Lines2d.AddBy2Points"
6334: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6335: stepName = "profile3.Lines2d.AddBy2Points"
6336: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6337: stepName = "profile3.Lines2d.AddBy2Points"
6338: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6339: stepName = "profile3.Lines2d.AddBy2Points"
6340: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6341: stepName = "profile3.Relations2d.AddKeypoint"
6342: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6343: stepName = "profile3.Relations2d.AddKeypoint"
6344: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6345: stepName = "profile3.Relations2d.AddKeypoint"
6346: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6347: stepName = "profile3.Relations2d.AddKeypoint"
6348: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6349: stepName = "profile3.Relations2d.AddFix"
6350: profile3.Relations2d.AddFix(line4)
6351: stepName = "profile3.Relations2d.AddFix"
6352: profile3.Relations2d.AddFix(line6)
6353: stepName = "profile3.Dimensions.Constraint"
6354: profile3.Dimensions.Constraint = False
6355: stepName = "profile3.Dimensions.AddLength"
6356: dimension8 = profile3.Dimensions.AddLength(line4)
6357: stepName = "profile3.Dimensions.AddLength"
6358: dimension9 = profile3.Dimensions.AddLength(line5)
6359: stepName = "profile3.End"
6360: validation10 = profile3.[End](12)
6361: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6362: stepName = "profile3.Visible"
6363: profile3.Visible = False
6364: stepName = "doc.SetGlobalParameter"
6365: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6366: stepName = "doc.SetGlobalParameter"
6367: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6368: stepName = "doc.SetGlobalParameter"
6369: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6370: stepName = "helpers.BodyVolume"
6371: volume11 = BodyVolume(doc)
6372: stepName = "doc.Models.AddBaseTab"
6373: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6374: stepName = "helpers.CheckFeature"
6375: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6376: stepName = "helpers.EdgeAt"
6377: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6378: stepName = "helpers.FlangeDiagnostic"
6379: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6380: stepName = "helpers.BodyVolume"
6381: volume15 = BodyVolume(doc)
6382: stepName = "model.MultiEdgeFlanges.Add"
6383: array98 = TypedArray("Object", New Object() {edge12})
6384: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array98, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6385: stepName = "helpers.CheckFeature"
6386: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6387: stepName = "helpers.FlangeRelief"
6388: FlangeRelief(flange14, "default", 0.003, -1.0)
            Case "S06d"
6390: stepName = "helpers.BasePlane"
6391: plane1 = BasePlane(doc, "XY")
6392: stepName = "doc.ProfileSets.Add"
6393: ps2 = doc.ProfileSets.Add()
6394: stepName = "ps2.Profiles.Add"
6395: profile3 = ps2.Profiles.Add(plane1)
6396: stepName = "profile3.Lines2d.AddBy2Points"
6397: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6398: stepName = "profile3.Lines2d.AddBy2Points"
6399: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6400: stepName = "profile3.Lines2d.AddBy2Points"
6401: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6402: stepName = "profile3.Lines2d.AddBy2Points"
6403: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6404: stepName = "profile3.Relations2d.AddKeypoint"
6405: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6406: stepName = "profile3.Relations2d.AddKeypoint"
6407: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6408: stepName = "profile3.Relations2d.AddKeypoint"
6409: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6410: stepName = "profile3.Relations2d.AddKeypoint"
6411: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6412: stepName = "profile3.Relations2d.AddFix"
6413: profile3.Relations2d.AddFix(line4)
6414: stepName = "profile3.Relations2d.AddFix"
6415: profile3.Relations2d.AddFix(line6)
6416: stepName = "profile3.Dimensions.Constraint"
6417: profile3.Dimensions.Constraint = False
6418: stepName = "profile3.Dimensions.AddLength"
6419: dimension8 = profile3.Dimensions.AddLength(line4)
6420: stepName = "profile3.Dimensions.AddLength"
6421: dimension9 = profile3.Dimensions.AddLength(line5)
6422: stepName = "profile3.End"
6423: validation10 = profile3.[End](12)
6424: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6425: stepName = "profile3.Visible"
6426: profile3.Visible = False
6427: stepName = "doc.SetGlobalParameter"
6428: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6429: stepName = "doc.SetGlobalParameter"
6430: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6431: stepName = "doc.SetGlobalParameter"
6432: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6433: stepName = "helpers.BodyVolume"
6434: volume11 = BodyVolume(doc)
6435: stepName = "doc.Models.AddBaseTab"
6436: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6437: stepName = "helpers.CheckFeature"
6438: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6439: stepName = "helpers.EdgeAt"
6440: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6441: stepName = "helpers.FlangeDiagnostic"
6442: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6443: stepName = "helpers.BodyVolume"
6444: volume15 = BodyVolume(doc)
6445: stepName = "model.MultiEdgeFlanges.Add"
6446: array99 = TypedArray("Object", New Object() {edge12})
6447: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array99, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), ApiConstant("FlangeFeatureConstants", "seFlangeBendReliefRound"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6448: stepName = "helpers.CheckFeature"
6449: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6450: stepName = "helpers.FlangeRelief"
6451: FlangeRelief(flange14, "round", -1.0, -1.0)
            Case "S07a"
6453: stepName = "helpers.BasePlane"
6454: plane1 = BasePlane(doc, "XY")
6455: stepName = "doc.ProfileSets.Add"
6456: ps2 = doc.ProfileSets.Add()
6457: stepName = "ps2.Profiles.Add"
6458: profile3 = ps2.Profiles.Add(plane1)
6459: stepName = "profile3.Lines2d.AddBy2Points"
6460: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6461: stepName = "profile3.Lines2d.AddBy2Points"
6462: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6463: stepName = "profile3.Lines2d.AddBy2Points"
6464: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6465: stepName = "profile3.Lines2d.AddBy2Points"
6466: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6467: stepName = "profile3.Relations2d.AddKeypoint"
6468: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6469: stepName = "profile3.Relations2d.AddKeypoint"
6470: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6471: stepName = "profile3.Relations2d.AddKeypoint"
6472: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6473: stepName = "profile3.Relations2d.AddKeypoint"
6474: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6475: stepName = "profile3.Relations2d.AddFix"
6476: profile3.Relations2d.AddFix(line4)
6477: stepName = "profile3.Relations2d.AddFix"
6478: profile3.Relations2d.AddFix(line6)
6479: stepName = "profile3.Dimensions.Constraint"
6480: profile3.Dimensions.Constraint = False
6481: stepName = "profile3.Dimensions.AddLength"
6482: dimension8 = profile3.Dimensions.AddLength(line4)
6483: stepName = "profile3.Dimensions.AddLength"
6484: dimension9 = profile3.Dimensions.AddLength(line5)
6485: stepName = "profile3.End"
6486: validation10 = profile3.[End](12)
6487: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6488: stepName = "profile3.Visible"
6489: profile3.Visible = False
6490: stepName = "doc.SetGlobalParameter"
6491: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6492: stepName = "doc.SetGlobalParameter"
6493: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6494: stepName = "doc.SetGlobalParameter"
6495: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6496: stepName = "helpers.BodyVolume"
6497: volume11 = BodyVolume(doc)
6498: stepName = "doc.Models.AddBaseTab"
6499: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6500: stepName = "helpers.CheckFeature"
6501: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6502: stepName = "helpers.EdgeAt"
6503: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
6504: stepName = "helpers.BodyVolume"
6505: volume14 = BodyVolume(doc)
6506: stepName = "model.Rounds.Add"
6507: array100 = TypedArray("Edge", New Object() {edge12})
6508: array101 = TypedArray("Double", New Object() {0.003})
6509: round13 = model.Rounds.Add(1, array100, array101)
6510: stepName = "helpers.CheckFeature"
6511: CheckFeature(doc, round13, volume14, "change", "model.Rounds.Add", False)
            Case "S07b"
6513: stepName = "helpers.BasePlane"
6514: plane1 = BasePlane(doc, "XY")
6515: stepName = "doc.ProfileSets.Add"
6516: ps2 = doc.ProfileSets.Add()
6517: stepName = "ps2.Profiles.Add"
6518: profile3 = ps2.Profiles.Add(plane1)
6519: stepName = "profile3.Lines2d.AddBy2Points"
6520: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6521: stepName = "profile3.Lines2d.AddBy2Points"
6522: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6523: stepName = "profile3.Lines2d.AddBy2Points"
6524: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6525: stepName = "profile3.Lines2d.AddBy2Points"
6526: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6527: stepName = "profile3.Relations2d.AddKeypoint"
6528: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6529: stepName = "profile3.Relations2d.AddKeypoint"
6530: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6531: stepName = "profile3.Relations2d.AddKeypoint"
6532: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6533: stepName = "profile3.Relations2d.AddKeypoint"
6534: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6535: stepName = "profile3.Relations2d.AddFix"
6536: profile3.Relations2d.AddFix(line4)
6537: stepName = "profile3.Relations2d.AddFix"
6538: profile3.Relations2d.AddFix(line6)
6539: stepName = "profile3.Dimensions.Constraint"
6540: profile3.Dimensions.Constraint = False
6541: stepName = "profile3.Dimensions.AddLength"
6542: dimension8 = profile3.Dimensions.AddLength(line4)
6543: stepName = "profile3.Dimensions.AddLength"
6544: dimension9 = profile3.Dimensions.AddLength(line5)
6545: stepName = "profile3.End"
6546: validation10 = profile3.[End](12)
6547: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6548: stepName = "profile3.Visible"
6549: profile3.Visible = False
6550: stepName = "doc.SetGlobalParameter"
6551: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6552: stepName = "doc.SetGlobalParameter"
6553: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6554: stepName = "doc.SetGlobalParameter"
6555: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6556: stepName = "helpers.BodyVolume"
6557: volume11 = BodyVolume(doc)
6558: stepName = "doc.Models.AddBaseTab"
6559: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6560: stepName = "helpers.CheckFeature"
6561: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6562: stepName = "helpers.EdgeAt"
6563: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
6564: stepName = "helpers.BodyVolume"
6565: volume14 = BodyVolume(doc)
6566: stepName = "model.Rounds.Add"
6567: array102 = TypedArray("Edge", New Object() {edge12})
6568: array103 = TypedArray("Double", New Object() {0.005})
6569: round13 = model.Rounds.Add(1, array102, array103)
6570: stepName = "helpers.CheckFeature"
6571: CheckFeature(doc, round13, volume14, "change", "model.Rounds.Add", False)
            Case "S07c"
6573: stepName = "helpers.BasePlane"
6574: plane1 = BasePlane(doc, "XY")
6575: stepName = "doc.ProfileSets.Add"
6576: ps2 = doc.ProfileSets.Add()
6577: stepName = "ps2.Profiles.Add"
6578: profile3 = ps2.Profiles.Add(plane1)
6579: stepName = "profile3.Lines2d.AddBy2Points"
6580: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6581: stepName = "profile3.Lines2d.AddBy2Points"
6582: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6583: stepName = "profile3.Lines2d.AddBy2Points"
6584: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6585: stepName = "profile3.Lines2d.AddBy2Points"
6586: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6587: stepName = "profile3.Relations2d.AddKeypoint"
6588: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6589: stepName = "profile3.Relations2d.AddKeypoint"
6590: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6591: stepName = "profile3.Relations2d.AddKeypoint"
6592: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6593: stepName = "profile3.Relations2d.AddKeypoint"
6594: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6595: stepName = "profile3.Relations2d.AddFix"
6596: profile3.Relations2d.AddFix(line4)
6597: stepName = "profile3.Relations2d.AddFix"
6598: profile3.Relations2d.AddFix(line6)
6599: stepName = "profile3.Dimensions.Constraint"
6600: profile3.Dimensions.Constraint = False
6601: stepName = "profile3.Dimensions.AddLength"
6602: dimension8 = profile3.Dimensions.AddLength(line4)
6603: stepName = "profile3.Dimensions.AddLength"
6604: dimension9 = profile3.Dimensions.AddLength(line5)
6605: stepName = "profile3.End"
6606: validation10 = profile3.[End](12)
6607: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6608: stepName = "profile3.Visible"
6609: profile3.Visible = False
6610: stepName = "doc.SetGlobalParameter"
6611: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6612: stepName = "doc.SetGlobalParameter"
6613: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6614: stepName = "doc.SetGlobalParameter"
6615: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6616: stepName = "helpers.BodyVolume"
6617: volume11 = BodyVolume(doc)
6618: stepName = "doc.Models.AddBaseTab"
6619: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6620: stepName = "helpers.CheckFeature"
6621: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6622: stepName = "helpers.EdgeAt"
6623: edge12 = EdgeAt(model, 0.0, 0.0, 0.001, 2)
6624: stepName = "helpers.EdgeAt"
6625: edge13 = EdgeAt(model, 0.1, 0.0, 0.001, 2)
6626: stepName = "helpers.EdgeAt"
6627: edge14 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
6628: stepName = "helpers.EdgeAt"
6629: edge15 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
6630: stepName = "helpers.BodyVolume"
6631: volume17 = BodyVolume(doc)
6632: stepName = "model.Rounds.Add"
6633: array104 = TypedArray("Edge", New Object() {edge12, edge13, edge14, edge15})
6634: array105 = TypedArray("Double", New Object() {0.003, 0.003, 0.003, 0.003})
6635: round16 = model.Rounds.Add(4, array104, array105)
6636: stepName = "helpers.CheckFeature"
6637: CheckFeature(doc, round16, volume17, "change", "model.Rounds.Add", False)
            Case "S13a"
6639: stepName = "helpers.BasePlane"
6640: plane1 = BasePlane(doc, "XY")
6641: stepName = "doc.ProfileSets.Add"
6642: ps2 = doc.ProfileSets.Add()
6643: stepName = "ps2.Profiles.Add"
6644: profile3 = ps2.Profiles.Add(plane1)
6645: stepName = "profile3.Lines2d.AddBy2Points"
6646: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6647: stepName = "profile3.Lines2d.AddBy2Points"
6648: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6649: stepName = "profile3.Lines2d.AddBy2Points"
6650: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6651: stepName = "profile3.Lines2d.AddBy2Points"
6652: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6653: stepName = "profile3.Relations2d.AddKeypoint"
6654: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6655: stepName = "profile3.Relations2d.AddKeypoint"
6656: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6657: stepName = "profile3.Relations2d.AddKeypoint"
6658: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6659: stepName = "profile3.Relations2d.AddKeypoint"
6660: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6661: stepName = "profile3.Relations2d.AddFix"
6662: profile3.Relations2d.AddFix(line4)
6663: stepName = "profile3.Relations2d.AddFix"
6664: profile3.Relations2d.AddFix(line6)
6665: stepName = "profile3.Dimensions.Constraint"
6666: profile3.Dimensions.Constraint = False
6667: stepName = "profile3.Dimensions.AddLength"
6668: dimension8 = profile3.Dimensions.AddLength(line4)
6669: stepName = "profile3.Dimensions.AddLength"
6670: dimension9 = profile3.Dimensions.AddLength(line5)
6671: stepName = "profile3.End"
6672: validation10 = profile3.[End](12)
6673: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6674: stepName = "profile3.Visible"
6675: profile3.Visible = False
6676: stepName = "doc.SetGlobalParameter"
6677: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6678: stepName = "doc.SetGlobalParameter"
6679: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6680: stepName = "doc.SetGlobalParameter"
6681: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6682: stepName = "helpers.BodyVolume"
6683: volume11 = BodyVolume(doc)
6684: stepName = "doc.Models.AddBaseTab"
6685: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6686: stepName = "helpers.CheckFeature"
6687: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6688: stepName = "helpers.FaceAt"
6689: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
6690: stepName = "doc.RefPlanes.AddParallelByDistance"
6691: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
6692: stepName = "doc.ProfileSets.Add"
6693: ps14 = doc.ProfileSets.Add()
6694: stepName = "ps14.Profiles.Add"
6695: profile15 = ps14.Profiles.Add(plane13)
6696: stepName = "profile15.Holes2d.Add"
6697: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
6698: stepName = "profile15.End"
6699: validation17 = profile15.[End](1)
6700: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
6701: stepName = "profile15.Visible"
6702: profile15.Visible = False
6703: stepName = "doc.HoleDataCollection.Add"
6704: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
6705: stepName = "helpers.BodyVolume"
6706: volume20 = BodyVolume(doc)
6707: stepName = "model.Holes.AddThroughAll"
6708: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
6709: stepName = "helpers.CheckFeature"
6710: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
            Case "S13b"
6712: stepName = "helpers.BasePlane"
6713: plane1 = BasePlane(doc, "XY")
6714: stepName = "doc.ProfileSets.Add"
6715: ps2 = doc.ProfileSets.Add()
6716: stepName = "ps2.Profiles.Add"
6717: profile3 = ps2.Profiles.Add(plane1)
6718: stepName = "profile3.Lines2d.AddBy2Points"
6719: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6720: stepName = "profile3.Lines2d.AddBy2Points"
6721: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6722: stepName = "profile3.Lines2d.AddBy2Points"
6723: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6724: stepName = "profile3.Lines2d.AddBy2Points"
6725: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6726: stepName = "profile3.Relations2d.AddKeypoint"
6727: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6728: stepName = "profile3.Relations2d.AddKeypoint"
6729: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6730: stepName = "profile3.Relations2d.AddKeypoint"
6731: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6732: stepName = "profile3.Relations2d.AddKeypoint"
6733: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6734: stepName = "profile3.Relations2d.AddFix"
6735: profile3.Relations2d.AddFix(line4)
6736: stepName = "profile3.Relations2d.AddFix"
6737: profile3.Relations2d.AddFix(line6)
6738: stepName = "profile3.Dimensions.Constraint"
6739: profile3.Dimensions.Constraint = False
6740: stepName = "profile3.Dimensions.AddLength"
6741: dimension8 = profile3.Dimensions.AddLength(line4)
6742: stepName = "profile3.Dimensions.AddLength"
6743: dimension9 = profile3.Dimensions.AddLength(line5)
6744: stepName = "profile3.End"
6745: validation10 = profile3.[End](12)
6746: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6747: stepName = "profile3.Visible"
6748: profile3.Visible = False
6749: stepName = "doc.SetGlobalParameter"
6750: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6751: stepName = "doc.SetGlobalParameter"
6752: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6753: stepName = "doc.SetGlobalParameter"
6754: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6755: stepName = "helpers.BodyVolume"
6756: volume11 = BodyVolume(doc)
6757: stepName = "doc.Models.AddBaseTab"
6758: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6759: stepName = "helpers.CheckFeature"
6760: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6761: stepName = "helpers.FaceAt"
6762: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
6763: stepName = "doc.RefPlanes.AddParallelByDistance"
6764: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
6765: stepName = "doc.ProfileSets.Add"
6766: ps14 = doc.ProfileSets.Add()
6767: stepName = "ps14.Profiles.Add"
6768: profile15 = ps14.Profiles.Add(plane13)
6769: stepName = "profile15.Holes2d.Add"
6770: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
6771: stepName = "profile15.End"
6772: validation17 = profile15.[End](1)
6773: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
6774: stepName = "profile15.Visible"
6775: profile15.Visible = False
6776: stepName = "doc.HoleDataCollection.Add"
6777: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
6778: stepName = "helpers.BodyVolume"
6779: volume20 = BodyVolume(doc)
6780: stepName = "model.Holes.AddThroughAll"
6781: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
6782: stepName = "helpers.CheckFeature"
6783: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
6784: stepName = "helpers.BasePlane"
6785: plane21 = BasePlane(doc, "XY")
6786: stepName = "helpers.BodyVolume"
6787: volume23 = BodyVolume(doc)
6788: stepName = "model.Patterns.AddByRectangular"
6789: array106 = TypedArray("Hole", New Object() {hole19})
6790: pattern22 = model.Patterns.AddByRectangular(1, array106, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
6791: stepName = "helpers.CheckFeature"
6792: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
            Case "S13c"
6794: stepName = "helpers.BasePlane"
6795: plane1 = BasePlane(doc, "XY")
6796: stepName = "doc.ProfileSets.Add"
6797: ps2 = doc.ProfileSets.Add()
6798: stepName = "ps2.Profiles.Add"
6799: profile3 = ps2.Profiles.Add(plane1)
6800: stepName = "profile3.Lines2d.AddBy2Points"
6801: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6802: stepName = "profile3.Lines2d.AddBy2Points"
6803: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6804: stepName = "profile3.Lines2d.AddBy2Points"
6805: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6806: stepName = "profile3.Lines2d.AddBy2Points"
6807: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6808: stepName = "profile3.Relations2d.AddKeypoint"
6809: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6810: stepName = "profile3.Relations2d.AddKeypoint"
6811: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6812: stepName = "profile3.Relations2d.AddKeypoint"
6813: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6814: stepName = "profile3.Relations2d.AddKeypoint"
6815: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6816: stepName = "profile3.Relations2d.AddFix"
6817: profile3.Relations2d.AddFix(line4)
6818: stepName = "profile3.Relations2d.AddFix"
6819: profile3.Relations2d.AddFix(line6)
6820: stepName = "profile3.Dimensions.Constraint"
6821: profile3.Dimensions.Constraint = False
6822: stepName = "profile3.Dimensions.AddLength"
6823: dimension8 = profile3.Dimensions.AddLength(line4)
6824: stepName = "profile3.Dimensions.AddLength"
6825: dimension9 = profile3.Dimensions.AddLength(line5)
6826: stepName = "profile3.End"
6827: validation10 = profile3.[End](12)
6828: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6829: stepName = "profile3.Visible"
6830: profile3.Visible = False
6831: stepName = "doc.SetGlobalParameter"
6832: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6833: stepName = "doc.SetGlobalParameter"
6834: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6835: stepName = "doc.SetGlobalParameter"
6836: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6837: stepName = "helpers.BodyVolume"
6838: volume11 = BodyVolume(doc)
6839: stepName = "doc.Models.AddBaseTab"
6840: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6841: stepName = "helpers.CheckFeature"
6842: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6843: stepName = "helpers.FaceAt"
6844: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
6845: stepName = "doc.RefPlanes.AddParallelByDistance"
6846: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
6847: stepName = "doc.ProfileSets.Add"
6848: ps14 = doc.ProfileSets.Add()
6849: stepName = "ps14.Profiles.Add"
6850: profile15 = ps14.Profiles.Add(plane13)
6851: stepName = "profile15.Holes2d.Add"
6852: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
6853: stepName = "profile15.End"
6854: validation17 = profile15.[End](1)
6855: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
6856: stepName = "profile15.Visible"
6857: profile15.Visible = False
6858: stepName = "doc.HoleDataCollection.Add"
6859: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
6860: stepName = "helpers.BodyVolume"
6861: volume20 = BodyVolume(doc)
6862: stepName = "model.Holes.AddThroughAll"
6863: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
6864: stepName = "helpers.CheckFeature"
6865: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
6866: stepName = "helpers.BasePlane"
6867: plane21 = BasePlane(doc, "XY")
6868: stepName = "helpers.BodyVolume"
6869: volume23 = BodyVolume(doc)
6870: stepName = "model.Patterns.AddByRectangular"
6871: array107 = TypedArray("Hole", New Object() {hole19})
6872: pattern22 = model.Patterns.AddByRectangular(1, array107, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
6873: stepName = "helpers.CheckFeature"
6874: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
6875: stepName = "helpers.BasePlane"
6876: plane24 = BasePlane(doc, "YZ")
6877: stepName = "doc.RefPlanes.AddParallelByDistance"
6878: plane25 = doc.RefPlanes.AddParallelByDistance(plane24, 0.05, PlaneSide(plane24, 0, 2))
6879: stepName = "helpers.BasePlane"
6880: plane26 = BasePlane(doc, "YZ")
6881: stepName = "doc.RefPlanes.AddParallelByDistance"
6882: plane27 = doc.RefPlanes.AddParallelByDistance(plane26, 0.05, PlaneSide(plane26, 0, 2))
6883: stepName = "helpers.BodyVolume"
6884: volume29 = BodyVolume(doc)
6885: stepName = "model.MirrorCopies.Add"
6886: array108 = TypedArray("Object", New Object() {hole19, pattern22})
6887: mirror28 = model.MirrorCopies.Add(plane27, 2, array108)
6888: stepName = "helpers.CheckFeature"
6889: CheckFeature(doc, mirror28, volume29, "change", "model.MirrorCopies.Add", False)
            Case "S13d"
6891: stepName = "helpers.BasePlane"
6892: plane1 = BasePlane(doc, "XY")
6893: stepName = "doc.ProfileSets.Add"
6894: ps2 = doc.ProfileSets.Add()
6895: stepName = "ps2.Profiles.Add"
6896: profile3 = ps2.Profiles.Add(plane1)
6897: stepName = "profile3.Lines2d.AddBy2Points"
6898: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6899: stepName = "profile3.Lines2d.AddBy2Points"
6900: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6901: stepName = "profile3.Lines2d.AddBy2Points"
6902: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6903: stepName = "profile3.Lines2d.AddBy2Points"
6904: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6905: stepName = "profile3.Relations2d.AddKeypoint"
6906: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6907: stepName = "profile3.Relations2d.AddKeypoint"
6908: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6909: stepName = "profile3.Relations2d.AddKeypoint"
6910: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6911: stepName = "profile3.Relations2d.AddKeypoint"
6912: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6913: stepName = "profile3.Relations2d.AddFix"
6914: profile3.Relations2d.AddFix(line4)
6915: stepName = "profile3.Relations2d.AddFix"
6916: profile3.Relations2d.AddFix(line6)
6917: stepName = "profile3.Dimensions.Constraint"
6918: profile3.Dimensions.Constraint = False
6919: stepName = "profile3.Dimensions.AddLength"
6920: dimension8 = profile3.Dimensions.AddLength(line4)
6921: stepName = "profile3.Dimensions.AddLength"
6922: dimension9 = profile3.Dimensions.AddLength(line5)
6923: stepName = "profile3.End"
6924: validation10 = profile3.[End](12)
6925: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6926: stepName = "profile3.Visible"
6927: profile3.Visible = False
6928: stepName = "doc.SetGlobalParameter"
6929: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6930: stepName = "doc.SetGlobalParameter"
6931: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6932: stepName = "doc.SetGlobalParameter"
6933: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6934: stepName = "helpers.BodyVolume"
6935: volume11 = BodyVolume(doc)
6936: stepName = "doc.Models.AddBaseTab"
6937: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6938: stepName = "helpers.CheckFeature"
6939: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6940: stepName = "helpers.FaceAt"
6941: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
6942: stepName = "doc.RefPlanes.AddParallelByDistance"
6943: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
6944: stepName = "doc.ProfileSets.Add"
6945: ps14 = doc.ProfileSets.Add()
6946: stepName = "ps14.Profiles.Add"
6947: profile15 = ps14.Profiles.Add(plane13)
6948: stepName = "profile15.Holes2d.Add"
6949: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
6950: stepName = "profile15.End"
6951: validation17 = profile15.[End](1)
6952: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
6953: stepName = "profile15.Visible"
6954: profile15.Visible = False
6955: stepName = "doc.HoleDataCollection.Add"
6956: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
6957: stepName = "helpers.BodyVolume"
6958: volume20 = BodyVolume(doc)
6959: stepName = "model.Holes.AddThroughAll"
6960: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
6961: stepName = "helpers.CheckFeature"
6962: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
6963: stepName = "helpers.BasePlane"
6964: plane21 = BasePlane(doc, "XY")
6965: stepName = "helpers.BodyVolume"
6966: volume23 = BodyVolume(doc)
6967: stepName = "model.Patterns.AddByRectangular"
6968: array109 = TypedArray("Hole", New Object() {hole19})
6969: pattern22 = model.Patterns.AddByRectangular(1, array109, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
6970: stepName = "helpers.CheckFeature"
6971: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
6972: stepName = "helpers.BasePlane"
6973: plane24 = BasePlane(doc, "YZ")
6974: stepName = "doc.RefPlanes.AddParallelByDistance"
6975: plane25 = doc.RefPlanes.AddParallelByDistance(plane24, 0.05, PlaneSide(plane24, 0, 2))
6976: stepName = "helpers.BasePlane"
6977: plane26 = BasePlane(doc, "YZ")
6978: stepName = "doc.RefPlanes.AddParallelByDistance"
6979: plane27 = doc.RefPlanes.AddParallelByDistance(plane26, 0.05, PlaneSide(plane26, 0, 2))
6980: stepName = "helpers.BodyVolume"
6981: volume29 = BodyVolume(doc)
6982: stepName = "model.MirrorCopies.Add"
6983: array110 = TypedArray("Object", New Object() {hole19, pattern22})
6984: mirror28 = model.MirrorCopies.Add(plane27, 2, array110)
6985: stepName = "helpers.CheckFeature"
6986: CheckFeature(doc, mirror28, volume29, "change", "model.MirrorCopies.Add", False)
6987: stepName = "helpers.MakeFlatPattern"
6988: MakeFlatPattern(doc, model)
            Case "A01a"
6990: stepName = "helpers.Dependency"
6991: filename1 = Dependency("P01a")
6992: stepName = "doc.Occurrences.AddByFilename"
6993: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6994: stepName = "helpers.ClearInitialRelations"
6995: ClearInitialRelations(occurrence2)
6996: stepName = "occurrence2.PutTransform"
6997: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6998: stepName = "doc.Relations3d.AddGround"
6999: ground3 = doc.Relations3d.AddGround(occurrence2)
7000: stepName = "helpers.Dependency"
7001: filename4 = Dependency("P02a")
7002: stepName = "doc.Occurrences.AddByFilename"
7003: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7004: stepName = "helpers.ClearInitialRelations"
7005: ClearInitialRelations(occurrence5)
7006: stepName = "occurrence5.PutTransform"
7007: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7008: stepName = "helpers.CheckAssembly"
7009: CheckAssembly(doc, 2, 1, 0)
            Case "A01b"
7011: stepName = "helpers.Dependency"
7012: filename1 = Dependency("P01a")
7013: stepName = "doc.Occurrences.AddByFilename"
7014: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7015: stepName = "helpers.ClearInitialRelations"
7016: ClearInitialRelations(occurrence2)
7017: stepName = "occurrence2.PutTransform"
7018: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7019: stepName = "doc.Relations3d.AddGround"
7020: ground3 = doc.Relations3d.AddGround(occurrence2)
7021: stepName = "helpers.Dependency"
7022: filename4 = Dependency("P02a")
7023: stepName = "doc.Occurrences.AddByFilename"
7024: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7025: stepName = "helpers.ClearInitialRelations"
7026: ClearInitialRelations(occurrence5)
7027: stepName = "occurrence5.PutTransform"
7028: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7029: stepName = "ground3.Delete"
7030: ground3.Delete()
7031: stepName = "helpers.CheckAssembly"
7032: CheckAssembly(doc, 2, 0, 0)
            Case "A01c"
7034: stepName = "helpers.Dependency"
7035: filename1 = Dependency("P01a")
7036: stepName = "doc.Occurrences.AddByFilename"
7037: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7038: stepName = "helpers.ClearInitialRelations"
7039: ClearInitialRelations(occurrence2)
7040: stepName = "occurrence2.PutTransform"
7041: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7042: stepName = "doc.Relations3d.AddGround"
7043: ground3 = doc.Relations3d.AddGround(occurrence2)
7044: stepName = "helpers.Dependency"
7045: filename4 = Dependency("P02a")
7046: stepName = "doc.Occurrences.AddByFilename"
7047: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7048: stepName = "helpers.ClearInitialRelations"
7049: ClearInitialRelations(occurrence5)
7050: stepName = "occurrence5.PutTransform"
7051: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7052: stepName = "doc.Relations3d.AddGround"
7053: ground6 = doc.Relations3d.AddGround(occurrence5)
7054: stepName = "helpers.CheckAssembly"
7055: CheckAssembly(doc, 2, 2, 0)
            Case "A01d"
7057: stepName = "helpers.Dependency"
7058: filename1 = Dependency("P01a")
7059: stepName = "doc.Occurrences.AddByFilename"
7060: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7061: stepName = "helpers.ClearInitialRelations"
7062: ClearInitialRelations(occurrence2)
7063: stepName = "occurrence2.PutTransform"
7064: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7065: stepName = "doc.Relations3d.AddGround"
7066: ground3 = doc.Relations3d.AddGround(occurrence2)
7067: stepName = "helpers.Dependency"
7068: filename4 = Dependency("P02a")
7069: stepName = "doc.Occurrences.AddByFilename"
7070: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7071: stepName = "helpers.ClearInitialRelations"
7072: ClearInitialRelations(occurrence5)
7073: stepName = "occurrence5.PutTransform"
7074: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7075: stepName = "occurrence5.Visible"
7076: occurrence5.Visible = False
7077: stepName = "helpers.CheckAssembly"
7078: CheckAssembly(doc, 2, 1, 0)
            Case "A01e"
7080: stepName = "helpers.Dependency"
7081: filename1 = Dependency("P01a")
7082: stepName = "doc.Occurrences.AddByFilename"
7083: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7084: stepName = "helpers.ClearInitialRelations"
7085: ClearInitialRelations(occurrence2)
7086: stepName = "occurrence2.PutTransform"
7087: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7088: stepName = "doc.Relations3d.AddGround"
7089: ground3 = doc.Relations3d.AddGround(occurrence2)
7090: stepName = "helpers.Dependency"
7091: filename4 = Dependency("P02a")
7092: stepName = "doc.Occurrences.AddByFilename"
7093: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7094: stepName = "helpers.ClearInitialRelations"
7095: ClearInitialRelations(occurrence5)
7096: stepName = "occurrence5.PutTransform"
7097: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7098: stepName = "helpers.SuppressOccurrence"
7099: SuppressOccurrence(occurrence5, True)
7100: stepName = "helpers.CheckAssembly"
7101: CheckAssembly(doc, 1, 1, 0)
            Case "A02a"
7103: stepName = "helpers.Dependency"
7104: filename1 = Dependency("P01a")
7105: stepName = "doc.Occurrences.AddByFilename"
7106: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7107: stepName = "helpers.ClearInitialRelations"
7108: ClearInitialRelations(occurrence2)
7109: stepName = "occurrence2.PutTransform"
7110: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7111: stepName = "doc.Relations3d.AddGround"
7112: ground3 = doc.Relations3d.AddGround(occurrence2)
7113: stepName = "helpers.Dependency"
7114: filename4 = Dependency("P02a")
7115: stepName = "doc.Occurrences.AddByFilename"
7116: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7117: stepName = "helpers.ClearInitialRelations"
7118: ClearInitialRelations(occurrence5)
7119: stepName = "occurrence5.PutTransform"
7120: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7121: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7122: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7123: stepName = "helpers.FaceAt"
7124: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
7125: stepName = "doc.CreateReference"
7126: reference8 = doc.CreateReference(occurrence5, face7)
7127: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7128: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7129: stepName = "helpers.FaceAt"
7130: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
7131: stepName = "doc.CreateReference"
7132: reference11 = doc.CreateReference(occurrence2, face10)
7133: stepName = "doc.Relations3d.AddPlanar"
7134: array111 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
7135: array112 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
7136: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array111, array112)
7137: stepName = "relation12.FixedOffset"
7138: relation12.FixedOffset = True
7139: stepName = "relation12.Offset"
7140: relation12.Offset = 0.0
7141: stepName = "relation12.NormalsAligned"
7142: relation12.NormalsAligned = False
7143: stepName = "helpers.CheckJoint"
7144: CheckJoint(relation12, "planar", 0.0, 0.0, False)
7145: stepName = "helpers.CheckAssembly"
7146: CheckAssembly(doc, 2, 2, 1)
            Case "A02b"
7148: stepName = "helpers.Dependency"
7149: filename1 = Dependency("P01a")
7150: stepName = "doc.Occurrences.AddByFilename"
7151: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7152: stepName = "helpers.ClearInitialRelations"
7153: ClearInitialRelations(occurrence2)
7154: stepName = "occurrence2.PutTransform"
7155: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7156: stepName = "doc.Relations3d.AddGround"
7157: ground3 = doc.Relations3d.AddGround(occurrence2)
7158: stepName = "helpers.Dependency"
7159: filename4 = Dependency("P02a")
7160: stepName = "doc.Occurrences.AddByFilename"
7161: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7162: stepName = "helpers.ClearInitialRelations"
7163: ClearInitialRelations(occurrence5)
7164: stepName = "occurrence5.PutTransform"
7165: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7166: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7167: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7168: stepName = "helpers.FaceAt"
7169: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
7170: stepName = "doc.CreateReference"
7171: reference8 = doc.CreateReference(occurrence5, face7)
7172: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7173: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7174: stepName = "helpers.FaceAt"
7175: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
7176: stepName = "doc.CreateReference"
7177: reference11 = doc.CreateReference(occurrence2, face10)
7178: stepName = "doc.Relations3d.AddPlanar"
7179: array113 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
7180: array114 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
7181: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array113, array114)
7182: stepName = "relation12.FixedOffset"
7183: relation12.FixedOffset = True
7184: stepName = "relation12.Offset"
7185: relation12.Offset = 0.005
7186: stepName = "relation12.NormalsAligned"
7187: relation12.NormalsAligned = False
7188: stepName = "helpers.CheckJoint"
7189: CheckJoint(relation12, "planar", 0.005, 0.0, False)
7190: stepName = "helpers.CheckAssembly"
7191: CheckAssembly(doc, 2, 2, 1)
            Case "A03a"
7193: stepName = "helpers.Dependency"
7194: filename1 = Dependency("P01a")
7195: stepName = "doc.Occurrences.AddByFilename"
7196: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7197: stepName = "helpers.ClearInitialRelations"
7198: ClearInitialRelations(occurrence2)
7199: stepName = "occurrence2.PutTransform"
7200: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7201: stepName = "doc.Relations3d.AddGround"
7202: ground3 = doc.Relations3d.AddGround(occurrence2)
7203: stepName = "helpers.Dependency"
7204: filename4 = Dependency("P02a")
7205: stepName = "doc.Occurrences.AddByFilename"
7206: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7207: stepName = "helpers.ClearInitialRelations"
7208: ClearInitialRelations(occurrence5)
7209: stepName = "occurrence5.PutTransform"
7210: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7211: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7212: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7213: stepName = "helpers.FaceAt"
7214: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
7215: stepName = "doc.CreateReference"
7216: reference8 = doc.CreateReference(occurrence5, face7)
7217: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7218: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7219: stepName = "helpers.FaceAt"
7220: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
7221: stepName = "doc.CreateReference"
7222: reference11 = doc.CreateReference(occurrence2, face10)
7223: stepName = "doc.Relations3d.AddPlanar"
7224: array115 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
7225: array116 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
7226: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array115, array116)
7227: stepName = "relation12.FixedOffset"
7228: relation12.FixedOffset = True
7229: stepName = "relation12.Offset"
7230: relation12.Offset = 0.0
7231: stepName = "relation12.NormalsAligned"
7232: relation12.NormalsAligned = True
7233: stepName = "helpers.CheckJoint"
7234: CheckJoint(relation12, "planar", 0.0, 0.0, True)
7235: stepName = "helpers.CheckAssembly"
7236: CheckAssembly(doc, 2, 2, 1)
            Case "A03b"
7238: stepName = "helpers.Dependency"
7239: filename1 = Dependency("P01a")
7240: stepName = "doc.Occurrences.AddByFilename"
7241: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7242: stepName = "helpers.ClearInitialRelations"
7243: ClearInitialRelations(occurrence2)
7244: stepName = "occurrence2.PutTransform"
7245: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7246: stepName = "doc.Relations3d.AddGround"
7247: ground3 = doc.Relations3d.AddGround(occurrence2)
7248: stepName = "helpers.Dependency"
7249: filename4 = Dependency("P02a")
7250: stepName = "doc.Occurrences.AddByFilename"
7251: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7252: stepName = "helpers.ClearInitialRelations"
7253: ClearInitialRelations(occurrence5)
7254: stepName = "occurrence5.PutTransform"
7255: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7256: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7257: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7258: stepName = "helpers.FaceAt"
7259: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
7260: stepName = "doc.CreateReference"
7261: reference8 = doc.CreateReference(occurrence5, face7)
7262: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7263: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7264: stepName = "helpers.FaceAt"
7265: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
7266: stepName = "doc.CreateReference"
7267: reference11 = doc.CreateReference(occurrence2, face10)
7268: stepName = "doc.Relations3d.AddPlanar"
7269: array117 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
7270: array118 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
7271: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array117, array118)
7272: stepName = "relation12.FixedOffset"
7273: relation12.FixedOffset = True
7274: stepName = "relation12.Offset"
7275: relation12.Offset = 0.005
7276: stepName = "relation12.NormalsAligned"
7277: relation12.NormalsAligned = True
7278: stepName = "helpers.CheckJoint"
7279: CheckJoint(relation12, "planar", 0.005, 0.0, True)
7280: stepName = "helpers.CheckAssembly"
7281: CheckAssembly(doc, 2, 2, 1)
            Case "A04a"
7283: stepName = "helpers.Dependency"
7284: filename1 = Dependency("P01a")
7285: stepName = "doc.Occurrences.AddByFilename"
7286: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7287: stepName = "helpers.ClearInitialRelations"
7288: ClearInitialRelations(occurrence2)
7289: stepName = "occurrence2.PutTransform"
7290: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7291: stepName = "doc.Relations3d.AddGround"
7292: ground3 = doc.Relations3d.AddGround(occurrence2)
7293: stepName = "helpers.Dependency"
7294: filename4 = Dependency("P02a")
7295: stepName = "doc.Occurrences.AddByFilename"
7296: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7297: stepName = "helpers.ClearInitialRelations"
7298: ClearInitialRelations(occurrence5)
7299: stepName = "occurrence5.PutTransform"
7300: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7301: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7302: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
7303: stepName = "helpers.FaceAt"
7304: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
7305: stepName = "doc.CreateReference"
7306: reference8 = doc.CreateReference(occurrence2, face7)
7307: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7308: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
7309: stepName = "helpers.FaceAt"
7310: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
7311: stepName = "doc.CreateReference"
7312: reference11 = doc.CreateReference(occurrence5, face10)
7313: stepName = "doc.Relations3d.AddAngular"
7314: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, occurrence2, occurrence5, 0.5235987755982988, True, True, True)
7315: stepName = "helpers.CheckJoint"
7316: CheckJoint(relation12, "angular", 0.0, 0.5235987755982988, False)
7317: stepName = "helpers.CheckAssembly"
7318: CheckAssembly(doc, 2, 2, 1)
            Case "A04b"
7320: stepName = "helpers.Dependency"
7321: filename1 = Dependency("P01a")
7322: stepName = "doc.Occurrences.AddByFilename"
7323: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7324: stepName = "helpers.ClearInitialRelations"
7325: ClearInitialRelations(occurrence2)
7326: stepName = "occurrence2.PutTransform"
7327: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7328: stepName = "doc.Relations3d.AddGround"
7329: ground3 = doc.Relations3d.AddGround(occurrence2)
7330: stepName = "helpers.Dependency"
7331: filename4 = Dependency("P02a")
7332: stepName = "doc.Occurrences.AddByFilename"
7333: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7334: stepName = "helpers.ClearInitialRelations"
7335: ClearInitialRelations(occurrence5)
7336: stepName = "occurrence5.PutTransform"
7337: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7338: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7339: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
7340: stepName = "helpers.FaceAt"
7341: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
7342: stepName = "doc.CreateReference"
7343: reference8 = doc.CreateReference(occurrence2, face7)
7344: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7345: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
7346: stepName = "helpers.FaceAt"
7347: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
7348: stepName = "doc.CreateReference"
7349: reference11 = doc.CreateReference(occurrence5, face10)
7350: stepName = "doc.Relations3d.AddAngular"
7351: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, occurrence2, occurrence5, 0.7853981633974483, True, True, True)
7352: stepName = "helpers.CheckJoint"
7353: CheckJoint(relation12, "angular", 0.0, 0.7853981633974483, False)
7354: stepName = "helpers.CheckAssembly"
7355: CheckAssembly(doc, 2, 2, 1)
            Case "A05a"
7357: stepName = "helpers.Dependency"
7358: filename1 = Dependency("P03a")
7359: stepName = "doc.Occurrences.AddByFilename"
7360: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7361: stepName = "helpers.ClearInitialRelations"
7362: ClearInitialRelations(occurrence2)
7363: stepName = "occurrence2.PutTransform"
7364: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7365: stepName = "doc.Relations3d.AddGround"
7366: ground3 = doc.Relations3d.AddGround(occurrence2)
7367: stepName = "helpers.Dependency"
7368: filename4 = Dependency("P16a")
7369: stepName = "doc.Occurrences.AddByFilename"
7370: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7371: stepName = "helpers.ClearInitialRelations"
7372: ClearInitialRelations(occurrence5)
7373: stepName = "occurrence5.PutTransform"
7374: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7375: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7376: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7377: stepName = "helpers.CurvedEdgeAt"
7378: edge7 = CurvedEdgeAt(componentmodel6, 0.0025, 0.0, 0.0, 0, 1, 0)
7379: stepName = "doc.CreateReference"
7380: reference8 = doc.CreateReference(occurrence5, edge7)
7381: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7382: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7383: stepName = "helpers.CurvedEdgeAt"
7384: edge10 = CurvedEdgeAt(componentmodel9, 0.0025, 0.0, 0.01, 0, 1, 0)
7385: stepName = "doc.CreateReference"
7386: reference11 = doc.CreateReference(occurrence2, edge10)
7387: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7388: componentmodel12 = occurrence5.OccurrenceDocument.Models.Item(1)
7389: stepName = "helpers.FaceAt"
7390: face13 = FaceAt(componentmodel12, 0.0025, 0.0, 0.0, 1, 0, 0)
7391: stepName = "doc.CreateReference"
7392: reference14 = doc.CreateReference(occurrence5, face13)
7393: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7394: componentmodel15 = occurrence2.OccurrenceDocument.Models.Item(1)
7395: stepName = "helpers.FaceAt"
7396: face16 = FaceAt(componentmodel15, 0.0025, 0.0, 0.01, -1, 0, 0)
7397: stepName = "doc.CreateReference"
7398: reference17 = doc.CreateReference(occurrence2, face16)
7399: stepName = "doc.Relations3d.AddAxial"
7400: axial18 = doc.Relations3d.AddAxial(reference14, reference17, False)
7401: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7402: componentmodel19 = occurrence5.OccurrenceDocument.Models.Item(1)
7403: stepName = "helpers.FaceAt"
7404: face20 = FaceAt(componentmodel19, 0.0025, 0.0, 0.0, 0, 0, -1)
7405: stepName = "doc.CreateReference"
7406: reference21 = doc.CreateReference(occurrence5, face20)
7407: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7408: componentmodel22 = occurrence2.OccurrenceDocument.Models.Item(1)
7409: stepName = "helpers.FaceAt"
7410: face23 = FaceAt(componentmodel22, 0.0025, 0.0, 0.01, 0, 0, 1)
7411: stepName = "doc.CreateReference"
7412: reference24 = doc.CreateReference(occurrence2, face23)
7413: stepName = "doc.Relations3d.AddPlanar"
7414: array119 = TypedArray("Double", New Object() {0.0025, 0.0, 0.0})
7415: array120 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
7416: relation25 = doc.Relations3d.AddPlanar(reference21, reference24, False, array119, array120)
7417: stepName = "relation25.FixedOffset"
7418: relation25.FixedOffset = True
7419: stepName = "relation25.Offset"
7420: relation25.Offset = 0.0
7421: stepName = "relation25.NormalsAligned"
7422: relation25.NormalsAligned = False
7423: stepName = "helpers.CheckJoint"
7424: CheckJoint(axial18, "axial", 0.0, 0.0, False)
7425: stepName = "helpers.CheckJoint"
7426: CheckJoint(relation25, "planar", 0.0, 0.0, False)
7427: stepName = "helpers.CheckAssembly"
7428: CheckAssembly(doc, 2, 3, 2)
            Case "A05b"
7430: stepName = "helpers.Dependency"
7431: filename1 = Dependency("P03a")
7432: stepName = "doc.Occurrences.AddByFilename"
7433: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7434: stepName = "helpers.ClearInitialRelations"
7435: ClearInitialRelations(occurrence2)
7436: stepName = "occurrence2.PutTransform"
7437: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7438: stepName = "doc.Relations3d.AddGround"
7439: ground3 = doc.Relations3d.AddGround(occurrence2)
7440: stepName = "helpers.Dependency"
7441: filename4 = Dependency("P16a")
7442: stepName = "doc.Occurrences.AddByFilename"
7443: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7444: stepName = "helpers.ClearInitialRelations"
7445: ClearInitialRelations(occurrence5)
7446: stepName = "occurrence5.PutTransform"
7447: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7448: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7449: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7450: stepName = "helpers.CurvedEdgeAt"
7451: edge7 = CurvedEdgeAt(componentmodel6, 0.0025, 0.0, 0.0, 0, 1, 0)
7452: stepName = "doc.CreateReference"
7453: reference8 = doc.CreateReference(occurrence5, edge7)
7454: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7455: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7456: stepName = "helpers.CurvedEdgeAt"
7457: edge10 = CurvedEdgeAt(componentmodel9, 0.0025, 0.0, 0.01, 0, 1, 0)
7458: stepName = "doc.CreateReference"
7459: reference11 = doc.CreateReference(occurrence2, edge10)
7460: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7461: componentmodel12 = occurrence5.OccurrenceDocument.Models.Item(1)
7462: stepName = "helpers.FaceAt"
7463: face13 = FaceAt(componentmodel12, 0.0025, 0.0, 0.0, 1, 0, 0)
7464: stepName = "doc.CreateReference"
7465: reference14 = doc.CreateReference(occurrence5, face13)
7466: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7467: componentmodel15 = occurrence2.OccurrenceDocument.Models.Item(1)
7468: stepName = "helpers.FaceAt"
7469: face16 = FaceAt(componentmodel15, 0.0025, 0.0, 0.01, -1, 0, 0)
7470: stepName = "doc.CreateReference"
7471: reference17 = doc.CreateReference(occurrence2, face16)
7472: stepName = "doc.Relations3d.AddAxial"
7473: axial18 = doc.Relations3d.AddAxial(reference14, reference17, False)
7474: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7475: componentmodel19 = occurrence5.OccurrenceDocument.Models.Item(1)
7476: stepName = "helpers.FaceAt"
7477: face20 = FaceAt(componentmodel19, 0.0025, 0.0, 0.0, 0, 0, -1)
7478: stepName = "doc.CreateReference"
7479: reference21 = doc.CreateReference(occurrence5, face20)
7480: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7481: componentmodel22 = occurrence2.OccurrenceDocument.Models.Item(1)
7482: stepName = "helpers.FaceAt"
7483: face23 = FaceAt(componentmodel22, 0.0025, 0.0, 0.01, 0, 0, 1)
7484: stepName = "doc.CreateReference"
7485: reference24 = doc.CreateReference(occurrence2, face23)
7486: stepName = "doc.Relations3d.AddPlanar"
7487: array121 = TypedArray("Double", New Object() {0.0025, 0.0, 0.0})
7488: array122 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
7489: relation25 = doc.Relations3d.AddPlanar(reference21, reference24, False, array121, array122)
7490: stepName = "relation25.FixedOffset"
7491: relation25.FixedOffset = True
7492: stepName = "relation25.Offset"
7493: relation25.Offset = 0.002
7494: stepName = "relation25.NormalsAligned"
7495: relation25.NormalsAligned = False
7496: stepName = "helpers.CheckJoint"
7497: CheckJoint(axial18, "axial", 0.0, 0.0, False)
7498: stepName = "helpers.CheckJoint"
7499: CheckJoint(relation25, "planar", 0.002, 0.0, False)
7500: stepName = "helpers.CheckAssembly"
7501: CheckAssembly(doc, 2, 3, 2)
            Case "A06a"
7503: stepName = "helpers.Dependency"
7504: filename1 = Dependency("P01a")
7505: stepName = "doc.Occurrences.AddByFilename"
7506: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7507: stepName = "helpers.ClearInitialRelations"
7508: ClearInitialRelations(occurrence2)
7509: stepName = "occurrence2.PutTransform"
7510: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7511: stepName = "doc.Relations3d.AddGround"
7512: ground3 = doc.Relations3d.AddGround(occurrence2)
7513: stepName = "helpers.Dependency"
7514: filename4 = Dependency("P16a")
7515: stepName = "doc.Occurrences.AddByFilename"
7516: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7517: stepName = "helpers.ClearInitialRelations"
7518: ClearInitialRelations(occurrence5)
7519: stepName = "occurrence5.PutTransform"
7520: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7521: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7522: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7523: stepName = "helpers.FaceAt"
7524: face7 = FaceAt(componentmodel6, 0.0025, 0.0, 0.01, 1, 0, 0)
7525: stepName = "doc.CreateReference"
7526: reference8 = doc.CreateReference(occurrence5, face7)
7527: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7528: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7529: stepName = "helpers.FaceAt"
7530: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
7531: stepName = "doc.CreateReference"
7532: reference11 = doc.CreateReference(occurrence2, face10)
7533: stepName = "doc.Relations3d.AddTangent"
7534: array123 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
7535: array124 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
7536: relation12 = doc.Relations3d.AddTangent(reference8, reference11, array123, array124, 0.0, True)
7537: stepName = "helpers.CheckJoint"
7538: CheckJoint(relation12, "tangent", 0.0, 0.0, False)
7539: stepName = "helpers.CheckAssembly"
7540: CheckAssembly(doc, 2, 2, 1)
            Case "A06b"
7542: stepName = "helpers.Dependency"
7543: filename1 = Dependency("P01a")
7544: stepName = "doc.Occurrences.AddByFilename"
7545: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7546: stepName = "helpers.ClearInitialRelations"
7547: ClearInitialRelations(occurrence2)
7548: stepName = "occurrence2.PutTransform"
7549: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7550: stepName = "doc.Relations3d.AddGround"
7551: ground3 = doc.Relations3d.AddGround(occurrence2)
7552: stepName = "helpers.Dependency"
7553: filename4 = Dependency("P16a")
7554: stepName = "doc.Occurrences.AddByFilename"
7555: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7556: stepName = "helpers.ClearInitialRelations"
7557: ClearInitialRelations(occurrence5)
7558: stepName = "occurrence5.PutTransform"
7559: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7560: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7561: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7562: stepName = "helpers.FaceAt"
7563: face7 = FaceAt(componentmodel6, 0.0025, 0.0, 0.01, 1, 0, 0)
7564: stepName = "doc.CreateReference"
7565: reference8 = doc.CreateReference(occurrence5, face7)
7566: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7567: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7568: stepName = "helpers.FaceAt"
7569: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
7570: stepName = "doc.CreateReference"
7571: reference11 = doc.CreateReference(occurrence2, face10)
7572: stepName = "doc.Relations3d.AddTangent"
7573: array125 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
7574: array126 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
7575: relation12 = doc.Relations3d.AddTangent(reference8, reference11, array125, array126, 0.0, False)
7576: stepName = "helpers.CheckJoint"
7577: CheckJoint(relation12, "tangent", 0.0, 0.0, False)
7578: stepName = "helpers.CheckAssembly"
7579: CheckAssembly(doc, 2, 2, 1)
            Case "A07a"
7581: stepName = "helpers.Dependency"
7582: filename1 = Dependency("P01a")
7583: stepName = "doc.Occurrences.AddByFilename"
7584: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7585: stepName = "helpers.ClearInitialRelations"
7586: ClearInitialRelations(occurrence2)
7587: stepName = "occurrence2.PutTransform"
7588: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7589: stepName = "doc.Relations3d.AddGround"
7590: ground3 = doc.Relations3d.AddGround(occurrence2)
7591: stepName = "helpers.Dependency"
7592: filename4 = Dependency("P02a")
7593: stepName = "doc.Occurrences.AddByFilename"
7594: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7595: stepName = "helpers.ClearInitialRelations"
7596: ClearInitialRelations(occurrence5)
7597: stepName = "occurrence5.PutTransform"
7598: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7599: stepName = "helpers.CheckAssembly"
7600: CheckAssembly(doc, 2, 1, 0)
            Case "A07b"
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
7620: stepName = "helpers.CheckAssembly"
7621: CheckAssembly(doc, 2, 1, 0)
            Case "A08a"
7623: stepName = "helpers.Dependency"
7624: filename1 = Dependency("P01a")
7625: stepName = "doc.Occurrences.AddByFilename"
7626: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7627: stepName = "helpers.ClearInitialRelations"
7628: ClearInitialRelations(occurrence2)
7629: stepName = "occurrence2.PutTransform"
7630: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7631: stepName = "doc.Relations3d.AddGround"
7632: ground3 = doc.Relations3d.AddGround(occurrence2)
7633: stepName = "helpers.Dependency"
7634: filename4 = Dependency("P02a")
7635: stepName = "doc.Occurrences.AddByFilename"
7636: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7637: stepName = "helpers.ClearInitialRelations"
7638: ClearInitialRelations(occurrence5)
7639: stepName = "occurrence5.PutTransform"
7640: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7641: stepName = "helpers.AssemblyState"
7642: array127 = TypedArray("Occurrence", New Object() {occurrence5})
7643: AssemblyState(doc, array127, "second", "master", True)
7644: stepName = "helpers.CheckAssembly"
7645: CheckAssembly(doc, 2, 1, 0)
            Case "A08b"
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
7665: stepName = "helpers.AssemblyState"
7666: array128 = TypedArray("Occurrence", New Object() {occurrence5})
7667: AssemblyState(doc, array128, "second", "second", True)
7668: stepName = "helpers.CheckAssembly"
7669: CheckAssembly(doc, 1, 1, 0)
            Case "A09a"
7671: stepName = "helpers.Dependency"
7672: filename1 = Dependency("P01a")
7673: stepName = "doc.Occurrences.AddByFilename"
7674: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7675: stepName = "helpers.ClearInitialRelations"
7676: ClearInitialRelations(occurrence2)
7677: stepName = "occurrence2.PutTransform"
7678: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7679: stepName = "doc.Relations3d.AddGround"
7680: ground3 = doc.Relations3d.AddGround(occurrence2)
7681: stepName = "helpers.Dependency"
7682: filename4 = Dependency("P02a")
7683: stepName = "doc.Occurrences.AddByFilename"
7684: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7685: stepName = "helpers.ClearInitialRelations"
7686: ClearInitialRelations(occurrence5)
7687: stepName = "occurrence5.PutTransform"
7688: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7689: stepName = "helpers.AssemblyState"
7690: array129 = TypedArray("Occurrence", New Object() {occurrence5})
7691: AssemblyState(doc, array129, "View1", "Default", False)
7692: stepName = "helpers.CheckAssembly"
7693: CheckAssembly(doc, 2, 1, 0)
            Case "A09b"
7695: stepName = "helpers.Dependency"
7696: filename1 = Dependency("P01a")
7697: stepName = "doc.Occurrences.AddByFilename"
7698: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7699: stepName = "helpers.ClearInitialRelations"
7700: ClearInitialRelations(occurrence2)
7701: stepName = "occurrence2.PutTransform"
7702: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7703: stepName = "doc.Relations3d.AddGround"
7704: ground3 = doc.Relations3d.AddGround(occurrence2)
7705: stepName = "helpers.Dependency"
7706: filename4 = Dependency("P02a")
7707: stepName = "doc.Occurrences.AddByFilename"
7708: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7709: stepName = "helpers.ClearInitialRelations"
7710: ClearInitialRelations(occurrence5)
7711: stepName = "occurrence5.PutTransform"
7712: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7713: stepName = "helpers.AssemblyState"
7714: array130 = TypedArray("Occurrence", New Object() {occurrence5})
7715: AssemblyState(doc, array130, "View1", "View1", False)
7716: stepName = "helpers.CheckAssembly"
7717: CheckAssembly(doc, 2, 1, 0)
            Case "A10a"
7719: stepName = "helpers.Dependency"
7720: filename1 = Dependency("P01a")
7721: stepName = "doc.Occurrences.AddByFilename"
7722: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7723: stepName = "helpers.ClearInitialRelations"
7724: ClearInitialRelations(occurrence2)
7725: stepName = "occurrence2.PutTransform"
7726: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7727: stepName = "doc.Relations3d.AddGround"
7728: ground3 = doc.Relations3d.AddGround(occurrence2)
7729: stepName = "helpers.Dependency"
7730: filename4 = Dependency("P02a")
7731: stepName = "doc.Occurrences.AddByFilename"
7732: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7733: stepName = "helpers.ClearInitialRelations"
7734: ClearInitialRelations(occurrence5)
7735: stepName = "occurrence5.PutTransform"
7736: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7737: stepName = "helpers.ApplyAppearance"
7738: ApplyAppearance(doc, occurrence2, "blue", "occurrence")
7739: stepName = "helpers.CheckAssembly"
7740: CheckAssembly(doc, 2, 1, 0)
            Case "A10b"
7742: stepName = "helpers.Dependency"
7743: filename1 = Dependency("P01a")
7744: stepName = "doc.Occurrences.AddByFilename"
7745: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7746: stepName = "helpers.ClearInitialRelations"
7747: ClearInitialRelations(occurrence2)
7748: stepName = "occurrence2.PutTransform"
7749: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7750: stepName = "doc.Relations3d.AddGround"
7751: ground3 = doc.Relations3d.AddGround(occurrence2)
7752: stepName = "helpers.Dependency"
7753: filename4 = Dependency("P02a")
7754: stepName = "doc.Occurrences.AddByFilename"
7755: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7756: stepName = "helpers.ClearInitialRelations"
7757: ClearInitialRelations(occurrence5)
7758: stepName = "occurrence5.PutTransform"
7759: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7760: stepName = "helpers.ApplyAppearance"
7761: ApplyAppearance(doc, occurrence2, "green", "occurrence")
7762: stepName = "helpers.CheckAssembly"
7763: CheckAssembly(doc, 2, 1, 0)
            Case "S08a"
7765: stepName = "helpers.BasePlane"
7766: plane1 = BasePlane(doc, "XZ")
7767: stepName = "doc.ProfileSets.Add"
7768: ps2 = doc.ProfileSets.Add()
7769: stepName = "ps2.Profiles.Add"
7770: profile3 = ps2.Profiles.Add(plane1)
7771: stepName = "profile3.Lines2d.AddBy2Points"
7772: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
7773: stepName = "profile3.Dimensions.Constraint"
7774: profile3.Dimensions.Constraint = False
7775: stepName = "profile3.Dimensions.AddLength"
7776: dimension5 = profile3.Dimensions.AddLength(line4)
7777: stepName = "profile3.Lines2d.AddBy2Points"
7778: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.03, 0), Coordinate(profile3, 0.05, 0.0, 0.03, 1))
7779: stepName = "profile3.Dimensions.Constraint"
7780: profile3.Dimensions.Constraint = False
7781: stepName = "profile3.Dimensions.AddLength"
7782: dimension7 = profile3.Dimensions.AddLength(line6)
7783: stepName = "profile3.Relations2d.AddKeypoint"
7784: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
7785: stepName = "profile3.Relations2d.AddFix"
7786: profile3.Relations2d.AddFix(line4)
7787: stepName = "profile3.End"
7788: validation8 = profile3.[End](12)
7789: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
7790: stepName = "profile3.Visible"
7791: profile3.Visible = False
7792: stepName = "doc.SetGlobalParameter"
7793: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7794: stepName = "doc.SetGlobalParameter"
7795: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7796: stepName = "doc.SetGlobalParameter"
7797: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7798: stepName = "helpers.BodyVolume"
7799: volume9 = BodyVolume(doc)
7800: stepName = "doc.Models.AddBaseContourFlange"
7801: model = InvokeTyped(doc.Models, "Models", "AddBaseContourFlange", New Object() {profile3, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igFinite"), ApiConstant("FeaturePropertyConstants", "igLeft"), 0.04, 0.001, 0.44, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7802: stepName = "helpers.CheckFeature"
7803: CheckFeature(doc, model, volume9, "add", "doc.Models.AddBaseContourFlange", True)
7804: stepName = "doc.Models.Item"
7805: model = doc.Models.Item(1)
7806: stepName = "helpers.CheckContourBase"
7807: CheckContourBase(doc, model, 0.05, 0.03, 0.04, 0.002, 0.001)
            Case "S08b"
7809: stepName = "helpers.BasePlane"
7810: plane1 = BasePlane(doc, "XZ")
7811: stepName = "doc.ProfileSets.Add"
7812: ps2 = doc.ProfileSets.Add()
7813: stepName = "ps2.Profiles.Add"
7814: profile3 = ps2.Profiles.Add(plane1)
7815: stepName = "profile3.Lines2d.AddBy2Points"
7816: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
7817: stepName = "profile3.Dimensions.Constraint"
7818: profile3.Dimensions.Constraint = False
7819: stepName = "profile3.Dimensions.AddLength"
7820: dimension5 = profile3.Dimensions.AddLength(line4)
7821: stepName = "profile3.Lines2d.AddBy2Points"
7822: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.03, 0), Coordinate(profile3, 0.05, 0.0, 0.03, 1))
7823: stepName = "profile3.Dimensions.Constraint"
7824: profile3.Dimensions.Constraint = False
7825: stepName = "profile3.Dimensions.AddLength"
7826: dimension7 = profile3.Dimensions.AddLength(line6)
7827: stepName = "profile3.Relations2d.AddKeypoint"
7828: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
7829: stepName = "profile3.Relations2d.AddFix"
7830: profile3.Relations2d.AddFix(line4)
7831: stepName = "profile3.End"
7832: validation8 = profile3.[End](12)
7833: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
7834: stepName = "profile3.Visible"
7835: profile3.Visible = False
7836: stepName = "doc.SetGlobalParameter"
7837: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7838: stepName = "doc.SetGlobalParameter"
7839: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7840: stepName = "doc.SetGlobalParameter"
7841: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7842: stepName = "helpers.BodyVolume"
7843: volume9 = BodyVolume(doc)
7844: stepName = "doc.Models.AddBaseContourFlange"
7845: model = InvokeTyped(doc.Models, "Models", "AddBaseContourFlange", New Object() {profile3, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igFinite"), ApiConstant("FeaturePropertyConstants", "igLeft"), 0.05, 0.001, 0.44, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7846: stepName = "helpers.CheckFeature"
7847: CheckFeature(doc, model, volume9, "add", "doc.Models.AddBaseContourFlange", True)
7848: stepName = "doc.Models.Item"
7849: model = doc.Models.Item(1)
7850: stepName = "helpers.CheckContourBase"
7851: CheckContourBase(doc, model, 0.05, 0.03, 0.05, 0.002, 0.001)
            Case "S11a"
7853: stepName = "helpers.BasePlane"
7854: plane1 = BasePlane(doc, "XY")
7855: stepName = "doc.ProfileSets.Add"
7856: ps2 = doc.ProfileSets.Add()
7857: stepName = "ps2.Profiles.Add"
7858: profile3 = ps2.Profiles.Add(plane1)
7859: stepName = "profile3.Lines2d.AddBy2Points"
7860: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7861: stepName = "profile3.Lines2d.AddBy2Points"
7862: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7863: stepName = "profile3.Lines2d.AddBy2Points"
7864: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7865: stepName = "profile3.Lines2d.AddBy2Points"
7866: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7867: stepName = "profile3.Relations2d.AddKeypoint"
7868: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7869: stepName = "profile3.Relations2d.AddKeypoint"
7870: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7871: stepName = "profile3.Relations2d.AddKeypoint"
7872: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7873: stepName = "profile3.Relations2d.AddKeypoint"
7874: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7875: stepName = "profile3.Relations2d.AddFix"
7876: profile3.Relations2d.AddFix(line4)
7877: stepName = "profile3.Relations2d.AddFix"
7878: profile3.Relations2d.AddFix(line6)
7879: stepName = "profile3.Dimensions.Constraint"
7880: profile3.Dimensions.Constraint = False
7881: stepName = "profile3.Dimensions.AddLength"
7882: dimension8 = profile3.Dimensions.AddLength(line4)
7883: stepName = "profile3.Dimensions.AddLength"
7884: dimension9 = profile3.Dimensions.AddLength(line5)
7885: stepName = "profile3.End"
7886: validation10 = profile3.[End](12)
7887: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7888: stepName = "profile3.Visible"
7889: profile3.Visible = False
7890: stepName = "doc.SetGlobalParameter"
7891: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7892: stepName = "doc.SetGlobalParameter"
7893: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7894: stepName = "doc.SetGlobalParameter"
7895: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7896: stepName = "helpers.BodyVolume"
7897: volume11 = BodyVolume(doc)
7898: stepName = "doc.Models.AddBaseTab"
7899: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7900: stepName = "helpers.CheckFeature"
7901: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7902: stepName = "helpers.EdgeAt"
7903: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
7904: stepName = "helpers.FlangeDiagnostic"
7905: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
7906: stepName = "helpers.BodyVolume"
7907: volume15 = BodyVolume(doc)
7908: stepName = "model.MultiEdgeFlanges.Add"
7909: array131 = TypedArray("Object", New Object() {edge12})
7910: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array131, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7911: stepName = "helpers.CheckFeature"
7912: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
7913: stepName = "helpers.FaceAt"
7914: face17 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
7915: stepName = "helpers.BendFace"
7916: bend18 = BendFace(model)
7917: stepName = "helpers.BodyVolume"
7918: volume19 = BodyVolume(doc)
7919: stepName = "model.Unbends.Add"
7920: unbend16 = InvokeTyped(model.Unbends, "Unbends", "Add", New Object() {face17, bend18})
7921: stepName = "helpers.CheckFeature"
7922: CheckFeature(doc, unbend16, volume19, "change", "model.Unbends.Add", False)
            Case "S11b"
7924: stepName = "helpers.BasePlane"
7925: plane1 = BasePlane(doc, "XY")
7926: stepName = "doc.ProfileSets.Add"
7927: ps2 = doc.ProfileSets.Add()
7928: stepName = "ps2.Profiles.Add"
7929: profile3 = ps2.Profiles.Add(plane1)
7930: stepName = "profile3.Lines2d.AddBy2Points"
7931: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7932: stepName = "profile3.Lines2d.AddBy2Points"
7933: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7934: stepName = "profile3.Lines2d.AddBy2Points"
7935: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7936: stepName = "profile3.Lines2d.AddBy2Points"
7937: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7938: stepName = "profile3.Relations2d.AddKeypoint"
7939: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7940: stepName = "profile3.Relations2d.AddKeypoint"
7941: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7942: stepName = "profile3.Relations2d.AddKeypoint"
7943: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7944: stepName = "profile3.Relations2d.AddKeypoint"
7945: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7946: stepName = "profile3.Relations2d.AddFix"
7947: profile3.Relations2d.AddFix(line4)
7948: stepName = "profile3.Relations2d.AddFix"
7949: profile3.Relations2d.AddFix(line6)
7950: stepName = "profile3.Dimensions.Constraint"
7951: profile3.Dimensions.Constraint = False
7952: stepName = "profile3.Dimensions.AddLength"
7953: dimension8 = profile3.Dimensions.AddLength(line4)
7954: stepName = "profile3.Dimensions.AddLength"
7955: dimension9 = profile3.Dimensions.AddLength(line5)
7956: stepName = "profile3.End"
7957: validation10 = profile3.[End](12)
7958: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7959: stepName = "profile3.Visible"
7960: profile3.Visible = False
7961: stepName = "doc.SetGlobalParameter"
7962: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7963: stepName = "doc.SetGlobalParameter"
7964: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7965: stepName = "doc.SetGlobalParameter"
7966: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7967: stepName = "helpers.BodyVolume"
7968: volume11 = BodyVolume(doc)
7969: stepName = "doc.Models.AddBaseTab"
7970: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7971: stepName = "helpers.CheckFeature"
7972: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7973: stepName = "helpers.EdgeAt"
7974: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
7975: stepName = "helpers.FlangeDiagnostic"
7976: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
7977: stepName = "helpers.BodyVolume"
7978: volume15 = BodyVolume(doc)
7979: stepName = "model.MultiEdgeFlanges.Add"
7980: array132 = TypedArray("Object", New Object() {edge12})
7981: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array132, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7982: stepName = "helpers.CheckFeature"
7983: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
7984: stepName = "helpers.FaceAt"
7985: face17 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
7986: stepName = "helpers.BendFace"
7987: bend18 = BendFace(model)
7988: stepName = "helpers.BodyVolume"
7989: volume19 = BodyVolume(doc)
7990: stepName = "model.Unbends.Add"
7991: unbend16 = InvokeTyped(model.Unbends, "Unbends", "Add", New Object() {face17, bend18})
7992: stepName = "helpers.CheckFeature"
7993: CheckFeature(doc, unbend16, volume19, "change", "model.Unbends.Add", False)
7994: stepName = "helpers.FlatBendFace"
7995: bend21 = FlatBendFace(model, 0.002)
7996: stepName = "helpers.BodyVolume"
7997: volume22 = BodyVolume(doc)
7998: stepName = "model.Rebends.Add"
7999: rebend20 = InvokeTyped(model.Rebends, "Rebends", "Add", New Object() {bend21})
8000: stepName = "helpers.CheckFeature"
8001: CheckFeature(doc, rebend20, volume22, "change", "model.Rebends.Add", False)
            Case "S12a"
8003: stepName = "helpers.BasePlane"
8004: plane1 = BasePlane(doc, "XY")
8005: stepName = "doc.ProfileSets.Add"
8006: ps2 = doc.ProfileSets.Add()
8007: stepName = "ps2.Profiles.Add"
8008: profile3 = ps2.Profiles.Add(plane1)
8009: stepName = "profile3.Lines2d.AddBy2Points"
8010: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
8011: stepName = "profile3.Lines2d.AddBy2Points"
8012: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
8013: stepName = "profile3.Lines2d.AddBy2Points"
8014: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
8015: stepName = "profile3.Lines2d.AddBy2Points"
8016: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
8017: stepName = "profile3.Relations2d.AddKeypoint"
8018: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8019: stepName = "profile3.Relations2d.AddKeypoint"
8020: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8021: stepName = "profile3.Relations2d.AddKeypoint"
8022: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8023: stepName = "profile3.Relations2d.AddKeypoint"
8024: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8025: stepName = "profile3.Relations2d.AddFix"
8026: profile3.Relations2d.AddFix(line4)
8027: stepName = "profile3.Relations2d.AddFix"
8028: profile3.Relations2d.AddFix(line6)
8029: stepName = "profile3.Dimensions.Constraint"
8030: profile3.Dimensions.Constraint = False
8031: stepName = "profile3.Dimensions.AddLength"
8032: dimension8 = profile3.Dimensions.AddLength(line4)
8033: stepName = "profile3.Dimensions.AddLength"
8034: dimension9 = profile3.Dimensions.AddLength(line5)
8035: stepName = "profile3.End"
8036: validation10 = profile3.[End](12)
8037: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
8038: stepName = "profile3.Visible"
8039: profile3.Visible = False
8040: stepName = "doc.SetGlobalParameter"
8041: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
8042: stepName = "doc.SetGlobalParameter"
8043: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
8044: stepName = "doc.SetGlobalParameter"
8045: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
8046: stepName = "helpers.BodyVolume"
8047: volume11 = BodyVolume(doc)
8048: stepName = "doc.Models.AddBaseTab"
8049: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
8050: stepName = "helpers.CheckFeature"
8051: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
8052: stepName = "helpers.EdgeAt"
8053: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
8054: stepName = "helpers.FlangeDiagnostic"
8055: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
8056: stepName = "helpers.BodyVolume"
8057: volume15 = BodyVolume(doc)
8058: stepName = "model.MultiEdgeFlanges.Add"
8059: array133 = TypedArray("Object", New Object() {edge12})
8060: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array133, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
8061: stepName = "helpers.CheckFeature"
8062: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
8063: stepName = "helpers.FaceAt"
8064: face17 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
8065: stepName = "helpers.BendFace"
8066: bend18 = BendFace(model)
8067: stepName = "helpers.BodyVolume"
8068: volume19 = BodyVolume(doc)
8069: stepName = "model.Unbends.Add"
8070: unbend16 = InvokeTyped(model.Unbends, "Unbends", "Add", New Object() {face17, bend18})
8071: stepName = "helpers.CheckFeature"
8072: CheckFeature(doc, unbend16, volume19, "change", "model.Unbends.Add", False)
8073: stepName = "helpers.FaceAt"
8074: face20 = FaceAt(model, 0.05, 0.055, 0.002, 0, 0, 1)
8075: stepName = "doc.RefPlanes.AddParallelByDistance"
8076: plane21 = doc.RefPlanes.AddParallelByDistance(face20, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
8077: stepName = "doc.ProfileSets.Add"
8078: ps22 = doc.ProfileSets.Add()
8079: stepName = "ps22.Profiles.Add"
8080: profile23 = ps22.Profiles.Add(plane21)
8081: stepName = "profile23.Lines2d.AddBy2Points"
8082: line24 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.04, 0.05, 0.002, 0), Coordinate(profile23, 0.04, 0.05, 0.002, 1), Coordinate(profile23, 0.06, 0.05, 0.002, 0), Coordinate(profile23, 0.06, 0.05, 0.002, 1))
8083: stepName = "profile23.Lines2d.AddBy2Points"
8084: line25 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.06, 0.05, 0.002, 0), Coordinate(profile23, 0.06, 0.05, 0.002, 1), Coordinate(profile23, 0.06, 0.066, 0.002, 0), Coordinate(profile23, 0.06, 0.066, 0.002, 1))
8085: stepName = "profile23.Lines2d.AddBy2Points"
8086: line26 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.06, 0.066, 0.002, 0), Coordinate(profile23, 0.06, 0.066, 0.002, 1), Coordinate(profile23, 0.04, 0.066, 0.002, 0), Coordinate(profile23, 0.04, 0.066, 0.002, 1))
8087: stepName = "profile23.Lines2d.AddBy2Points"
8088: line27 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.04, 0.066, 0.002, 0), Coordinate(profile23, 0.04, 0.066, 0.002, 1), Coordinate(profile23, 0.04, 0.05, 0.002, 0), Coordinate(profile23, 0.04, 0.05, 0.002, 1))
8089: stepName = "profile23.Relations2d.AddKeypoint"
8090: profile23.Relations2d.AddKeypoint(line24, 1, line25, 0)
8091: stepName = "profile23.Relations2d.AddKeypoint"
8092: profile23.Relations2d.AddKeypoint(line25, 1, line26, 0)
8093: stepName = "profile23.Relations2d.AddKeypoint"
8094: profile23.Relations2d.AddKeypoint(line26, 1, line27, 0)
8095: stepName = "profile23.Relations2d.AddKeypoint"
8096: profile23.Relations2d.AddKeypoint(line27, 1, line24, 0)
8097: stepName = "profile23.Relations2d.AddFix"
8098: profile23.Relations2d.AddFix(line24)
8099: stepName = "profile23.Relations2d.AddFix"
8100: profile23.Relations2d.AddFix(line26)
8101: stepName = "profile23.Dimensions.Constraint"
8102: profile23.Dimensions.Constraint = False
8103: stepName = "profile23.Dimensions.AddLength"
8104: dimension28 = profile23.Dimensions.AddLength(line24)
8105: stepName = "profile23.Dimensions.AddLength"
8106: dimension29 = profile23.Dimensions.AddLength(line25)
8107: stepName = "profile23.End"
8108: validation30 = profile23.[End](12)
8109: If CInt(validation30) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation30))
8110: stepName = "profile23.Visible"
8111: profile23.Visible = False
8112: stepName = "helpers.BodyVolume"
8113: volume32 = BodyVolume(doc)
8114: stepName = "model.ExtrudedCutouts.AddThroughAll"
8115: feature31 = model.ExtrudedCutouts.AddThroughAll(profile23, 1, PlaneSide(plane21, 2, 1))
8116: stepName = "helpers.CheckFeature"
8117: CheckFeature(doc, feature31, volume32, "change", "model.ExtrudedCutouts.AddThroughAll", False)
8118: stepName = "helpers.FlatBendFace"
8119: bend34 = FlatBendFace(model, 0.002)
8120: stepName = "helpers.BodyVolume"
8121: volume35 = BodyVolume(doc)
8122: stepName = "model.Rebends.Add"
8123: rebend33 = InvokeTyped(model.Rebends, "Rebends", "Add", New Object() {bend34})
8124: stepName = "helpers.CheckFeature"
8125: CheckFeature(doc, rebend33, volume35, "change", "model.Rebends.Add", False)
            Case "S14a"
8127: stepName = "helpers.BasePlane"
8128: plane1 = BasePlane(doc, "XY")
8129: stepName = "doc.ProfileSets.Add"
8130: ps2 = doc.ProfileSets.Add()
8131: stepName = "ps2.Profiles.Add"
8132: profile3 = ps2.Profiles.Add(plane1)
8133: stepName = "profile3.Lines2d.AddBy2Points"
8134: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
8135: stepName = "profile3.Lines2d.AddBy2Points"
8136: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
8137: stepName = "profile3.Lines2d.AddBy2Points"
8138: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
8139: stepName = "profile3.Lines2d.AddBy2Points"
8140: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
8141: stepName = "profile3.Relations2d.AddKeypoint"
8142: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8143: stepName = "profile3.Relations2d.AddKeypoint"
8144: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8145: stepName = "profile3.Relations2d.AddKeypoint"
8146: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8147: stepName = "profile3.Relations2d.AddKeypoint"
8148: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8149: stepName = "profile3.Relations2d.AddFix"
8150: profile3.Relations2d.AddFix(line4)
8151: stepName = "profile3.Relations2d.AddFix"
8152: profile3.Relations2d.AddFix(line6)
8153: stepName = "profile3.Dimensions.Constraint"
8154: profile3.Dimensions.Constraint = False
8155: stepName = "profile3.Dimensions.AddLength"
8156: dimension8 = profile3.Dimensions.AddLength(line4)
8157: stepName = "profile3.Dimensions.AddLength"
8158: dimension9 = profile3.Dimensions.AddLength(line5)
8159: stepName = "profile3.End"
8160: validation10 = profile3.[End](12)
8161: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
8162: stepName = "profile3.Visible"
8163: profile3.Visible = False
8164: stepName = "doc.SetGlobalParameter"
8165: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
8166: stepName = "doc.SetGlobalParameter"
8167: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
8168: stepName = "doc.SetGlobalParameter"
8169: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
8170: stepName = "helpers.BodyVolume"
8171: volume11 = BodyVolume(doc)
8172: stepName = "doc.Models.AddBaseTab"
8173: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
8174: stepName = "helpers.CheckFeature"
8175: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
8176: stepName = "helpers.EdgeAt"
8177: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
8178: stepName = "helpers.FlangeDiagnostic"
8179: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
8180: stepName = "helpers.BodyVolume"
8181: volume15 = BodyVolume(doc)
8182: stepName = "model.MultiEdgeFlanges.Add"
8183: array134 = TypedArray("Object", New Object() {edge12})
8184: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array134, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
8185: stepName = "helpers.CheckFeature"
8186: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
8187: stepName = "helpers.BasePlane"
8188: plane16 = BasePlane(doc, "XZ")
8189: stepName = "doc.RefPlanes.AddParallelByDistance"
8190: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 1, 2))
8191: stepName = "helpers.BasePlane"
8192: plane18 = BasePlane(doc, "XZ")
8193: stepName = "doc.RefPlanes.AddParallelByDistance"
8194: plane19 = doc.RefPlanes.AddParallelByDistance(plane18, 0.03, PlaneSide(plane18, 1, 2))
8195: stepName = "helpers.BodyVolume"
8196: volume21 = BodyVolume(doc)
8197: stepName = "model.MirrorCopies.Add"
8198: array135 = TypedArray("MultiEdgeFlange", New Object() {flange14})
8199: mirror20 = model.MirrorCopies.Add(plane19, 1, array135)
8200: stepName = "helpers.CheckFeature"
8201: CheckFeature(doc, mirror20, volume21, "change", "model.MirrorCopies.Add", False)
            Case "S15a"
8203: stepName = "helpers.BasePlane"
8204: plane1 = BasePlane(doc, "XY")
8205: stepName = "doc.ProfileSets.Add"
8206: ps2 = doc.ProfileSets.Add()
8207: stepName = "ps2.Profiles.Add"
8208: profile3 = ps2.Profiles.Add(plane1)
8209: stepName = "profile3.Lines2d.AddBy2Points"
8210: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
8211: stepName = "profile3.Lines2d.AddBy2Points"
8212: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
8213: stepName = "profile3.Lines2d.AddBy2Points"
8214: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
8215: stepName = "profile3.Lines2d.AddBy2Points"
8216: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
8217: stepName = "profile3.Relations2d.AddKeypoint"
8218: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8219: stepName = "profile3.Relations2d.AddKeypoint"
8220: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8221: stepName = "profile3.Relations2d.AddKeypoint"
8222: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8223: stepName = "profile3.Relations2d.AddKeypoint"
8224: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8225: stepName = "profile3.Relations2d.AddFix"
8226: profile3.Relations2d.AddFix(line4)
8227: stepName = "profile3.Relations2d.AddFix"
8228: profile3.Relations2d.AddFix(line6)
8229: stepName = "profile3.Dimensions.Constraint"
8230: profile3.Dimensions.Constraint = False
8231: stepName = "profile3.Dimensions.AddLength"
8232: dimension8 = profile3.Dimensions.AddLength(line4)
8233: stepName = "profile3.Dimensions.AddLength"
8234: dimension9 = profile3.Dimensions.AddLength(line5)
8235: stepName = "profile3.End"
8236: validation10 = profile3.[End](12)
8237: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
8238: stepName = "profile3.Visible"
8239: profile3.Visible = False
8240: stepName = "doc.SetGlobalParameter"
8241: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
8242: stepName = "doc.SetGlobalParameter"
8243: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
8244: stepName = "doc.SetGlobalParameter"
8245: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
8246: stepName = "helpers.BodyVolume"
8247: volume11 = BodyVolume(doc)
8248: stepName = "doc.Models.AddBaseTab"
8249: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
8250: stepName = "helpers.CheckFeature"
8251: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
8252: stepName = "helpers.EdgeAt"
8253: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
8254: stepName = "helpers.EdgeAt"
8255: edge13 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
8256: stepName = "helpers.BodyVolume"
8257: volume15 = BodyVolume(doc)
8258: stepName = "model.Rounds.Add"
8259: array136 = TypedArray("Edge", New Object() {edge12, edge13})
8260: array137 = TypedArray("Double", New Object() {0.003, 0.003})
8261: round14 = model.Rounds.Add(2, array136, array137)
8262: stepName = "helpers.CheckFeature"
8263: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "S15b"
8265: stepName = "helpers.BasePlane"
8266: plane1 = BasePlane(doc, "XY")
8267: stepName = "doc.ProfileSets.Add"
8268: ps2 = doc.ProfileSets.Add()
8269: stepName = "ps2.Profiles.Add"
8270: profile3 = ps2.Profiles.Add(plane1)
8271: stepName = "profile3.Lines2d.AddBy2Points"
8272: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
8273: stepName = "profile3.Lines2d.AddBy2Points"
8274: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
8275: stepName = "profile3.Lines2d.AddBy2Points"
8276: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
8277: stepName = "profile3.Lines2d.AddBy2Points"
8278: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
8279: stepName = "profile3.Relations2d.AddKeypoint"
8280: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8281: stepName = "profile3.Relations2d.AddKeypoint"
8282: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8283: stepName = "profile3.Relations2d.AddKeypoint"
8284: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8285: stepName = "profile3.Relations2d.AddKeypoint"
8286: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8287: stepName = "profile3.Relations2d.AddFix"
8288: profile3.Relations2d.AddFix(line4)
8289: stepName = "profile3.Relations2d.AddFix"
8290: profile3.Relations2d.AddFix(line6)
8291: stepName = "profile3.Dimensions.Constraint"
8292: profile3.Dimensions.Constraint = False
8293: stepName = "profile3.Dimensions.AddLength"
8294: dimension8 = profile3.Dimensions.AddLength(line4)
8295: stepName = "profile3.Dimensions.AddLength"
8296: dimension9 = profile3.Dimensions.AddLength(line5)
8297: stepName = "profile3.End"
8298: validation10 = profile3.[End](12)
8299: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
8300: stepName = "profile3.Visible"
8301: profile3.Visible = False
8302: stepName = "doc.SetGlobalParameter"
8303: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
8304: stepName = "doc.SetGlobalParameter"
8305: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
8306: stepName = "doc.SetGlobalParameter"
8307: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
8308: stepName = "helpers.BodyVolume"
8309: volume11 = BodyVolume(doc)
8310: stepName = "doc.Models.AddBaseTab"
8311: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
8312: stepName = "helpers.CheckFeature"
8313: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
8314: stepName = "helpers.EdgeAt"
8315: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
8316: stepName = "helpers.EdgeAt"
8317: edge13 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
8318: stepName = "helpers.BodyVolume"
8319: volume15 = BodyVolume(doc)
8320: stepName = "model.Rounds.Add"
8321: array138 = TypedArray("Edge", New Object() {edge12, edge13})
8322: array139 = TypedArray("Double", New Object() {0.003, 0.003})
8323: round14 = model.Rounds.Add(2, array138, array139)
8324: stepName = "helpers.CheckFeature"
8325: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
8326: stepName = "helpers.FaceAt"
8327: face16 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
8328: stepName = "doc.RefPlanes.AddParallelByDistance"
8329: plane17 = doc.RefPlanes.AddParallelByDistance(face16, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
8330: stepName = "doc.ProfileSets.Add"
8331: ps18 = doc.ProfileSets.Add()
8332: stepName = "ps18.Profiles.Add"
8333: profile19 = ps18.Profiles.Add(plane17)
8334: stepName = "profile19.Lines2d.AddBy2Points"
8335: line20 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, -0.005, 0.05, 0.002, 0), Coordinate(profile19, -0.005, 0.05, 0.002, 1), Coordinate(profile19, 0.01, 0.05, 0.002, 0), Coordinate(profile19, 0.01, 0.05, 0.002, 1))
8336: stepName = "profile19.Lines2d.AddBy2Points"
8337: line21 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, 0.01, 0.05, 0.002, 0), Coordinate(profile19, 0.01, 0.05, 0.002, 1), Coordinate(profile19, 0.01, 0.065, 0.002, 0), Coordinate(profile19, 0.01, 0.065, 0.002, 1))
8338: stepName = "profile19.Lines2d.AddBy2Points"
8339: line22 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, 0.01, 0.065, 0.002, 0), Coordinate(profile19, 0.01, 0.065, 0.002, 1), Coordinate(profile19, -0.005, 0.065, 0.002, 0), Coordinate(profile19, -0.005, 0.065, 0.002, 1))
8340: stepName = "profile19.Lines2d.AddBy2Points"
8341: line23 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, -0.005, 0.065, 0.002, 0), Coordinate(profile19, -0.005, 0.065, 0.002, 1), Coordinate(profile19, -0.005, 0.05, 0.002, 0), Coordinate(profile19, -0.005, 0.05, 0.002, 1))
8342: stepName = "profile19.Relations2d.AddKeypoint"
8343: profile19.Relations2d.AddKeypoint(line20, 1, line21, 0)
8344: stepName = "profile19.Relations2d.AddKeypoint"
8345: profile19.Relations2d.AddKeypoint(line21, 1, line22, 0)
8346: stepName = "profile19.Relations2d.AddKeypoint"
8347: profile19.Relations2d.AddKeypoint(line22, 1, line23, 0)
8348: stepName = "profile19.Relations2d.AddKeypoint"
8349: profile19.Relations2d.AddKeypoint(line23, 1, line20, 0)
8350: stepName = "profile19.Relations2d.AddFix"
8351: profile19.Relations2d.AddFix(line20)
8352: stepName = "profile19.Relations2d.AddFix"
8353: profile19.Relations2d.AddFix(line22)
8354: stepName = "profile19.Dimensions.Constraint"
8355: profile19.Dimensions.Constraint = False
8356: stepName = "profile19.Dimensions.AddLength"
8357: dimension24 = profile19.Dimensions.AddLength(line20)
8358: stepName = "profile19.Dimensions.AddLength"
8359: dimension25 = profile19.Dimensions.AddLength(line21)
8360: stepName = "profile19.End"
8361: validation26 = profile19.[End](12)
8362: If CInt(validation26) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation26))
8363: stepName = "profile19.Visible"
8364: profile19.Visible = False
8365: stepName = "helpers.BodyVolume"
8366: volume28 = BodyVolume(doc)
8367: stepName = "model.ExtrudedCutouts.AddThroughAll"
8368: feature27 = model.ExtrudedCutouts.AddThroughAll(profile19, 1, PlaneSide(plane17, 2, 1))
8369: stepName = "helpers.CheckFeature"
8370: CheckFeature(doc, feature27, volume28, "change", "model.ExtrudedCutouts.AddThroughAll", False)
            Case "X01a"
8372: stepName = "helpers.BasePlane"
8373: plane1 = BasePlane(doc, "XY")
8374: stepName = "doc.ProfileSets.Add"
8375: ps2 = doc.ProfileSets.Add()
8376: stepName = "ps2.Profiles.Add"
8377: profile3 = ps2.Profiles.Add(plane1)
8378: stepName = "profile3.Lines2d.AddBy2Points"
8379: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
8380: stepName = "profile3.Lines2d.AddBy2Points"
8381: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
8382: stepName = "profile3.Lines2d.AddBy2Points"
8383: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1))
8384: stepName = "profile3.Lines2d.AddBy2Points"
8385: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
8386: stepName = "profile3.Relations2d.AddKeypoint"
8387: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8388: stepName = "profile3.Relations2d.AddKeypoint"
8389: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8390: stepName = "profile3.Relations2d.AddKeypoint"
8391: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8392: stepName = "profile3.Relations2d.AddKeypoint"
8393: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8394: stepName = "profile3.Relations2d.AddFix"
8395: profile3.Relations2d.AddFix(line4)
8396: stepName = "profile3.Relations2d.AddFix"
8397: profile3.Relations2d.AddFix(line6)
8398: stepName = "profile3.Dimensions.Constraint"
8399: profile3.Dimensions.Constraint = False
8400: stepName = "profile3.Dimensions.AddLength"
8401: dimension8 = profile3.Dimensions.AddLength(line4)
8402: stepName = "profile3.Dimensions.AddLength"
8403: dimension9 = profile3.Dimensions.AddLength(line5)
8404: stepName = "profile3.Lines2d.AddBy2Points"
8405: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
8406: stepName = "profile3.Lines2d.AddBy2Points"
8407: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
8408: stepName = "profile3.Lines2d.AddBy2Points"
8409: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
8410: stepName = "profile3.Lines2d.AddBy2Points"
8411: line13 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
8412: stepName = "profile3.Relations2d.AddKeypoint"
8413: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
8414: stepName = "profile3.Relations2d.AddKeypoint"
8415: profile3.Relations2d.AddKeypoint(line11, 1, line12, 0)
8416: stepName = "profile3.Relations2d.AddKeypoint"
8417: profile3.Relations2d.AddKeypoint(line12, 1, line13, 0)
8418: stepName = "profile3.Relations2d.AddKeypoint"
8419: profile3.Relations2d.AddKeypoint(line13, 1, line10, 0)
8420: stepName = "profile3.Relations2d.AddFix"
8421: profile3.Relations2d.AddFix(line10)
8422: stepName = "profile3.Relations2d.AddFix"
8423: profile3.Relations2d.AddFix(line12)
8424: stepName = "profile3.Dimensions.Constraint"
8425: profile3.Dimensions.Constraint = False
8426: stepName = "profile3.Dimensions.AddLength"
8427: dimension14 = profile3.Dimensions.AddLength(line10)
8428: stepName = "profile3.Dimensions.AddLength"
8429: dimension15 = profile3.Dimensions.AddLength(line11)
8430: stepName = "profile3.End"
8431: validation16 = profile3.[End](1)
8432: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
8433: stepName = "profile3.Visible"
8434: profile3.Visible = False
8435: stepName = "helpers.BodyVolume"
8436: volume17 = BodyVolume(doc)
8437: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8438: array140 = TypedArray("Profile", New Object() {profile3})
8439: model = doc.Models.AddFiniteExtrudedProtrusion(1, array140, PlaneSide(plane1, 2, 2), 0.005)
8440: stepName = "helpers.CheckFeature"
8441: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8442: stepName = "model.ExtrudedProtrusions.Item"
8443: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "X01b"
8445: stepName = "helpers.BasePlane"
8446: plane1 = BasePlane(doc, "XY")
8447: stepName = "doc.ProfileSets.Add"
8448: ps2 = doc.ProfileSets.Add()
8449: stepName = "ps2.Profiles.Add"
8450: profile3 = ps2.Profiles.Add(plane1)
8451: stepName = "profile3.Lines2d.AddBy2Points"
8452: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
8453: stepName = "profile3.Lines2d.AddBy2Points"
8454: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
8455: stepName = "profile3.Lines2d.AddBy2Points"
8456: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1))
8457: stepName = "profile3.Lines2d.AddBy2Points"
8458: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
8459: stepName = "profile3.Relations2d.AddKeypoint"
8460: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8461: stepName = "profile3.Relations2d.AddKeypoint"
8462: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8463: stepName = "profile3.Relations2d.AddKeypoint"
8464: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8465: stepName = "profile3.Relations2d.AddKeypoint"
8466: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8467: stepName = "profile3.Relations2d.AddFix"
8468: profile3.Relations2d.AddFix(line4)
8469: stepName = "profile3.Relations2d.AddFix"
8470: profile3.Relations2d.AddFix(line6)
8471: stepName = "profile3.Dimensions.Constraint"
8472: profile3.Dimensions.Constraint = False
8473: stepName = "profile3.Dimensions.AddLength"
8474: dimension8 = profile3.Dimensions.AddLength(line4)
8475: stepName = "profile3.Dimensions.AddLength"
8476: dimension9 = profile3.Dimensions.AddLength(line5)
8477: stepName = "profile3.Lines2d.AddBy2Points"
8478: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
8479: stepName = "profile3.Lines2d.AddBy2Points"
8480: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
8481: stepName = "profile3.Lines2d.AddBy2Points"
8482: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
8483: stepName = "profile3.Lines2d.AddBy2Points"
8484: line13 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
8485: stepName = "profile3.Relations2d.AddKeypoint"
8486: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
8487: stepName = "profile3.Relations2d.AddKeypoint"
8488: profile3.Relations2d.AddKeypoint(line11, 1, line12, 0)
8489: stepName = "profile3.Relations2d.AddKeypoint"
8490: profile3.Relations2d.AddKeypoint(line12, 1, line13, 0)
8491: stepName = "profile3.Relations2d.AddKeypoint"
8492: profile3.Relations2d.AddKeypoint(line13, 1, line10, 0)
8493: stepName = "profile3.Relations2d.AddFix"
8494: profile3.Relations2d.AddFix(line10)
8495: stepName = "profile3.Relations2d.AddFix"
8496: profile3.Relations2d.AddFix(line12)
8497: stepName = "profile3.Dimensions.Constraint"
8498: profile3.Dimensions.Constraint = False
8499: stepName = "profile3.Dimensions.AddLength"
8500: dimension14 = profile3.Dimensions.AddLength(line10)
8501: stepName = "profile3.Dimensions.AddLength"
8502: dimension15 = profile3.Dimensions.AddLength(line11)
8503: stepName = "profile3.End"
8504: validation16 = profile3.[End](1)
8505: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
8506: stepName = "profile3.Visible"
8507: profile3.Visible = False
8508: stepName = "helpers.BodyVolume"
8509: volume17 = BodyVolume(doc)
8510: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8511: array141 = TypedArray("Profile", New Object() {profile3})
8512: model = doc.Models.AddFiniteExtrudedProtrusion(1, array141, PlaneSide(plane1, 2, 2), 0.005)
8513: stepName = "helpers.CheckFeature"
8514: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8515: stepName = "model.ExtrudedProtrusions.Item"
8516: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "X01c"
8518: stepName = "helpers.BasePlane"
8519: plane1 = BasePlane(doc, "XY")
8520: stepName = "doc.ProfileSets.Add"
8521: ps2 = doc.ProfileSets.Add()
8522: stepName = "ps2.Profiles.Add"
8523: profile3 = ps2.Profiles.Add(plane1)
8524: stepName = "profile3.Lines2d.AddBy2Points"
8525: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
8526: stepName = "profile3.Lines2d.AddBy2Points"
8527: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
8528: stepName = "profile3.Lines2d.AddBy2Points"
8529: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
8530: stepName = "profile3.Lines2d.AddBy2Points"
8531: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
8532: stepName = "profile3.Relations2d.AddKeypoint"
8533: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8534: stepName = "profile3.Relations2d.AddKeypoint"
8535: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8536: stepName = "profile3.Relations2d.AddKeypoint"
8537: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8538: stepName = "profile3.Relations2d.AddKeypoint"
8539: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8540: stepName = "profile3.Relations2d.AddFix"
8541: profile3.Relations2d.AddFix(line4)
8542: stepName = "profile3.Relations2d.AddFix"
8543: profile3.Relations2d.AddFix(line6)
8544: stepName = "profile3.End"
8545: validation8 = profile3.[End](1)
8546: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
8547: stepName = "profile3.Visible"
8548: profile3.Visible = False
8549: stepName = "helpers.BodyVolume"
8550: volume9 = BodyVolume(doc)
8551: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8552: array142 = TypedArray("Profile", New Object() {profile3})
8553: model = doc.Models.AddFiniteExtrudedProtrusion(1, array142, PlaneSide(plane1, 2, 2), 0.005)
8554: stepName = "helpers.CheckFeature"
8555: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8556: stepName = "model.ExtrudedProtrusions.Item"
8557: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X02a"
8559: stepName = "helpers.BasePlane"
8560: plane1 = BasePlane(doc, "XY")
8561: stepName = "doc.ProfileSets.Add"
8562: ps2 = doc.ProfileSets.Add()
8563: stepName = "ps2.Profiles.Add"
8564: profile3 = ps2.Profiles.Add(plane1)
8565: stepName = "profile3.Lines2d.AddBy2Points"
8566: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1))
8567: stepName = "profile3.Lines2d.AddBy2Points"
8568: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1))
8569: stepName = "profile3.Lines2d.AddBy2Points"
8570: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1))
8571: stepName = "profile3.Lines2d.AddBy2Points"
8572: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1))
8573: stepName = "profile3.Relations2d.AddKeypoint"
8574: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8575: stepName = "profile3.Relations2d.AddKeypoint"
8576: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8577: stepName = "profile3.Relations2d.AddKeypoint"
8578: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8579: stepName = "profile3.Relations2d.AddKeypoint"
8580: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8581: stepName = "profile3.Relations2d.AddFix"
8582: profile3.Relations2d.AddFix(line4)
8583: stepName = "profile3.Relations2d.AddFix"
8584: profile3.Relations2d.AddFix(line6)
8585: stepName = "profile3.Dimensions.Constraint"
8586: profile3.Dimensions.Constraint = False
8587: stepName = "profile3.Dimensions.AddLength"
8588: dimension8 = profile3.Dimensions.AddLength(line4)
8589: stepName = "profile3.Dimensions.AddLength"
8590: dimension9 = profile3.Dimensions.AddLength(line5)
8591: stepName = "profile3.Circles2d.AddByCenterRadius"
8592: circle10 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.005)
8593: stepName = "profile3.Relations2d.AddFix"
8594: profile3.Relations2d.AddFix(circle10)
8595: stepName = "profile3.Dimensions.Constraint"
8596: profile3.Dimensions.Constraint = False
8597: stepName = "profile3.Dimensions.AddCircularDiameter"
8598: dimension11 = profile3.Dimensions.AddCircularDiameter(circle10)
8599: stepName = "profile3.End"
8600: validation12 = profile3.[End](8193)
8601: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
8602: stepName = "profile3.Visible"
8603: profile3.Visible = False
8604: stepName = "helpers.BodyVolume"
8605: volume13 = BodyVolume(doc)
8606: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8607: array143 = TypedArray("Profile", New Object() {profile3})
8608: model = doc.Models.AddFiniteExtrudedProtrusion(1, array143, PlaneSide(plane1, 2, 2), 0.005)
8609: stepName = "helpers.CheckFeature"
8610: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8611: stepName = "model.ExtrudedProtrusions.Item"
8612: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X02b"
8614: stepName = "helpers.BasePlane"
8615: plane1 = BasePlane(doc, "XY")
8616: stepName = "doc.ProfileSets.Add"
8617: ps2 = doc.ProfileSets.Add()
8618: stepName = "ps2.Profiles.Add"
8619: profile3 = ps2.Profiles.Add(plane1)
8620: stepName = "profile3.Circles2d.AddByCenterRadius"
8621: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.005)
8622: stepName = "profile3.Relations2d.AddFix"
8623: profile3.Relations2d.AddFix(circle4)
8624: stepName = "profile3.End"
8625: validation5 = profile3.[End](1)
8626: If CInt(validation5) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation5))
8627: stepName = "profile3.Visible"
8628: profile3.Visible = False
8629: stepName = "helpers.BodyVolume"
8630: volume6 = BodyVolume(doc)
8631: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8632: array144 = TypedArray("Profile", New Object() {profile3})
8633: model = doc.Models.AddFiniteExtrudedProtrusion(1, array144, PlaneSide(plane1, 2, 2), 0.005)
8634: stepName = "helpers.CheckFeature"
8635: CheckFeature(doc, model, volume6, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8636: stepName = "model.ExtrudedProtrusions.Item"
8637: feature7 = model.ExtrudedProtrusions.Item(1)
            Case "X02c"
8639: stepName = "helpers.BasePlane"
8640: plane1 = BasePlane(doc, "XY")
8641: stepName = "doc.ProfileSets.Add"
8642: ps2 = doc.ProfileSets.Add()
8643: stepName = "ps2.Profiles.Add"
8644: profile3 = ps2.Profiles.Add(plane1)
8645: stepName = "profile3.Lines2d.AddBy2Points"
8646: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1))
8647: stepName = "profile3.Lines2d.AddBy2Points"
8648: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1))
8649: stepName = "profile3.Lines2d.AddBy2Points"
8650: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1))
8651: stepName = "profile3.Lines2d.AddBy2Points"
8652: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1))
8653: stepName = "profile3.Relations2d.AddKeypoint"
8654: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8655: stepName = "profile3.Relations2d.AddKeypoint"
8656: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8657: stepName = "profile3.Relations2d.AddKeypoint"
8658: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8659: stepName = "profile3.Relations2d.AddKeypoint"
8660: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8661: stepName = "profile3.Relations2d.AddFix"
8662: profile3.Relations2d.AddFix(line4)
8663: stepName = "profile3.Relations2d.AddFix"
8664: profile3.Relations2d.AddFix(line6)
8665: stepName = "profile3.End"
8666: validation8 = profile3.[End](1)
8667: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
8668: stepName = "profile3.Visible"
8669: profile3.Visible = False
8670: stepName = "helpers.BodyVolume"
8671: volume9 = BodyVolume(doc)
8672: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8673: array145 = TypedArray("Profile", New Object() {profile3})
8674: model = doc.Models.AddFiniteExtrudedProtrusion(1, array145, PlaneSide(plane1, 2, 2), 0.005)
8675: stepName = "helpers.CheckFeature"
8676: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8677: stepName = "model.ExtrudedProtrusions.Item"
8678: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X03a"
8680: stepName = "helpers.BasePlane"
8681: plane1 = BasePlane(doc, "XY")
8682: stepName = "doc.ProfileSets.Add"
8683: ps2 = doc.ProfileSets.Add()
8684: stepName = "ps2.Profiles.Add"
8685: profile3 = ps2.Profiles.Add(plane1)
8686: stepName = "profile3.Lines2d.AddBy2Points"
8687: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
8688: stepName = "profile3.Lines2d.AddBy2Points"
8689: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
8690: stepName = "profile3.Lines2d.AddBy2Points"
8691: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
8692: stepName = "profile3.Lines2d.AddBy2Points"
8693: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
8694: stepName = "profile3.Relations2d.AddKeypoint"
8695: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8696: stepName = "profile3.Relations2d.AddKeypoint"
8697: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8698: stepName = "profile3.Relations2d.AddKeypoint"
8699: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8700: stepName = "profile3.Relations2d.AddKeypoint"
8701: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8702: stepName = "profile3.Relations2d.AddFix"
8703: profile3.Relations2d.AddFix(line4)
8704: stepName = "profile3.Relations2d.AddFix"
8705: profile3.Relations2d.AddFix(line6)
8706: stepName = "profile3.End"
8707: validation8 = profile3.[End](1)
8708: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
8709: stepName = "profile3.Visible"
8710: profile3.Visible = False
8711: stepName = "helpers.BodyVolume"
8712: volume9 = BodyVolume(doc)
8713: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8714: array146 = TypedArray("Profile", New Object() {profile3})
8715: model = doc.Models.AddFiniteExtrudedProtrusion(1, array146, PlaneSide(plane1, 2, 2), 0.005)
8716: stepName = "helpers.CheckFeature"
8717: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8718: stepName = "model.ExtrudedProtrusions.Item"
8719: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X03b"
8721: stepName = "helpers.BasePlane"
8722: plane1 = BasePlane(doc, "XY")
8723: stepName = "doc.ProfileSets.Add"
8724: ps2 = doc.ProfileSets.Add()
8725: stepName = "ps2.Profiles.Add"
8726: profile3 = ps2.Profiles.Add(plane1)
8727: stepName = "profile3.Lines2d.AddBy2Points"
8728: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
8729: stepName = "profile3.Lines2d.AddBy2Points"
8730: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
8731: stepName = "profile3.Lines2d.AddBy2Points"
8732: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
8733: stepName = "profile3.Lines2d.AddBy2Points"
8734: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
8735: stepName = "profile3.Relations2d.AddKeypoint"
8736: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8737: stepName = "profile3.Relations2d.AddKeypoint"
8738: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8739: stepName = "profile3.Relations2d.AddKeypoint"
8740: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8741: stepName = "profile3.Relations2d.AddKeypoint"
8742: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8743: stepName = "profile3.Relations2d.AddFix"
8744: profile3.Relations2d.AddFix(line4)
8745: stepName = "profile3.Relations2d.AddFix"
8746: profile3.Relations2d.AddFix(line6)
8747: stepName = "profile3.End"
8748: validation8 = profile3.[End](1)
8749: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
8750: stepName = "profile3.Visible"
8751: profile3.Visible = False
8752: stepName = "helpers.BodyVolume"
8753: volume9 = BodyVolume(doc)
8754: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8755: array147 = TypedArray("Profile", New Object() {profile3})
8756: model = doc.Models.AddFiniteExtrudedProtrusion(1, array147, PlaneSide(plane1, 2, 2), 0.005)
8757: stepName = "helpers.CheckFeature"
8758: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8759: stepName = "model.ExtrudedProtrusions.Item"
8760: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X03c"
8762: stepName = "helpers.BasePlane"
8763: plane1 = BasePlane(doc, "XY")
8764: stepName = "doc.ProfileSets.Add"
8765: ps2 = doc.ProfileSets.Add()
8766: stepName = "ps2.Profiles.Add"
8767: profile3 = ps2.Profiles.Add(plane1)
8768: stepName = "profile3.Lines2d.AddBy2Points"
8769: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
8770: stepName = "profile3.Lines2d.AddBy2Points"
8771: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
8772: stepName = "profile3.Lines2d.AddBy2Points"
8773: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
8774: stepName = "profile3.Lines2d.AddBy2Points"
8775: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
8776: stepName = "profile3.Lines2d.AddBy2Points"
8777: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
8778: stepName = "profile3.Lines2d.AddBy2Points"
8779: line9 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.05, 0.03, 0.0, 0), Coordinate(profile3, 0.05, 0.03, 0.0, 1))
8780: stepName = "profile3.Lines2d.AddBy2Points"
8781: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.03, 0.0, 0), Coordinate(profile3, 0.05, 0.03, 0.0, 1), Coordinate(profile3, 0.02, 0.03, 0.0, 0), Coordinate(profile3, 0.02, 0.03, 0.0, 1))
8782: stepName = "profile3.Lines2d.AddBy2Points"
8783: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.03, 0.0, 0), Coordinate(profile3, 0.02, 0.03, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
8784: stepName = "profile3.Relations2d.AddKeypoint"
8785: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8786: stepName = "profile3.Relations2d.AddKeypoint"
8787: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8788: stepName = "profile3.Relations2d.AddKeypoint"
8789: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8790: stepName = "profile3.Relations2d.AddKeypoint"
8791: profile3.Relations2d.AddKeypoint(line7, 1, line8, 0)
8792: stepName = "profile3.Relations2d.AddKeypoint"
8793: profile3.Relations2d.AddKeypoint(line8, 1, line9, 0)
8794: stepName = "profile3.Relations2d.AddKeypoint"
8795: profile3.Relations2d.AddKeypoint(line9, 1, line10, 0)
8796: stepName = "profile3.Relations2d.AddKeypoint"
8797: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
8798: stepName = "profile3.Relations2d.AddKeypoint"
8799: profile3.Relations2d.AddKeypoint(line11, 1, line4, 0)
8800: stepName = "profile3.Relations2d.AddFix"
8801: profile3.Relations2d.AddFix(line4)
8802: stepName = "profile3.Relations2d.AddFix"
8803: profile3.Relations2d.AddFix(line6)
8804: stepName = "profile3.Relations2d.AddFix"
8805: profile3.Relations2d.AddFix(line8)
8806: stepName = "profile3.Relations2d.AddFix"
8807: profile3.Relations2d.AddFix(line10)
8808: stepName = "profile3.End"
8809: validation12 = profile3.[End](1)
8810: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
8811: stepName = "profile3.Visible"
8812: profile3.Visible = False
8813: stepName = "helpers.BodyVolume"
8814: volume13 = BodyVolume(doc)
8815: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8816: array148 = TypedArray("Profile", New Object() {profile3})
8817: model = doc.Models.AddFiniteExtrudedProtrusion(1, array148, PlaneSide(plane1, 2, 2), 0.005)
8818: stepName = "helpers.CheckFeature"
8819: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8820: stepName = "model.ExtrudedProtrusions.Item"
8821: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X04a"
8823: stepName = "helpers.BasePlane"
8824: plane1 = BasePlane(doc, "XY")
8825: stepName = "doc.ProfileSets.Add"
8826: ps2 = doc.ProfileSets.Add()
8827: stepName = "ps2.Profiles.Add"
8828: profile3 = ps2.Profiles.Add(plane1)
8829: stepName = "profile3.Lines2d.AddBy2Points"
8830: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
8831: stepName = "profile3.Lines2d.AddBy2Points"
8832: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
8833: stepName = "profile3.Lines2d.AddBy2Points"
8834: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
8835: stepName = "profile3.Lines2d.AddBy2Points"
8836: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
8837: stepName = "profile3.Relations2d.AddKeypoint"
8838: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8839: stepName = "profile3.Relations2d.AddKeypoint"
8840: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8841: stepName = "profile3.Relations2d.AddKeypoint"
8842: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8843: stepName = "profile3.Relations2d.AddKeypoint"
8844: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8845: stepName = "profile3.Relations2d.AddFix"
8846: profile3.Relations2d.AddFix(line4)
8847: stepName = "profile3.Relations2d.AddFix"
8848: profile3.Relations2d.AddFix(line6)
8849: stepName = "profile3.Dimensions.Constraint"
8850: profile3.Dimensions.Constraint = False
8851: stepName = "profile3.Dimensions.AddLength"
8852: dimension8 = profile3.Dimensions.AddLength(line4)
8853: stepName = "profile3.Dimensions.AddLength"
8854: dimension9 = profile3.Dimensions.AddLength(line5)
8855: stepName = "profile3.End"
8856: validation10 = profile3.[End](12)
8857: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
8858: stepName = "profile3.Visible"
8859: profile3.Visible = False
8860: stepName = "helpers.BodyVolume"
8861: volume11 = BodyVolume(doc)
8862: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8863: array149 = TypedArray("Profile", New Object() {profile3})
8864: model = doc.Models.AddFiniteExtrudedProtrusion(1, array149, PlaneSide(plane1, 2, 2), 0.01)
8865: stepName = "helpers.CheckFeature"
8866: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8867: stepName = "model.ExtrudedProtrusions.Item"
8868: feature12 = model.ExtrudedProtrusions.Item(1)
8869: stepName = "helpers.FaceAt"
8870: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
8871: stepName = "doc.RefPlanes.AddParallelByDistance"
8872: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
8873: stepName = "doc.ProfileSets.Add"
8874: ps15 = doc.ProfileSets.Add()
8875: stepName = "ps15.Profiles.Add"
8876: profile16 = ps15.Profiles.Add(plane14)
8877: stepName = "profile16.Lines2d.AddBy2Points"
8878: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.015, 0.01, 0), Coordinate(profile16, -0.005, 0.015, 0.01, 1), Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1))
8879: stepName = "profile16.Dimensions.Constraint"
8880: profile16.Dimensions.Constraint = False
8881: stepName = "profile16.Dimensions.AddLength"
8882: dimension18 = profile16.Dimensions.AddLength(line17)
8883: stepName = "profile16.Lines2d.AddBy2Points"
8884: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1))
8885: stepName = "profile16.Dimensions.Constraint"
8886: profile16.Dimensions.Constraint = False
8887: stepName = "profile16.Dimensions.AddLength"
8888: dimension20 = profile16.Dimensions.AddLength(line19)
8889: stepName = "profile16.Lines2d.AddBy2Points"
8890: line21 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.015, 0.01, 0), Coordinate(profile16, 0.005, 0.015, 0.01, 1))
8891: stepName = "profile16.Dimensions.Constraint"
8892: profile16.Dimensions.Constraint = False
8893: stepName = "profile16.Dimensions.AddLength"
8894: dimension22 = profile16.Dimensions.AddLength(line21)
8895: stepName = "profile16.Relations2d.AddKeypoint"
8896: profile16.Relations2d.AddKeypoint(line17, 1, line19, 0)
8897: stepName = "profile16.Relations2d.AddKeypoint"
8898: profile16.Relations2d.AddKeypoint(line19, 1, line21, 0)
8899: stepName = "profile16.Relations2d.AddFix"
8900: profile16.Relations2d.AddFix(line17)
8901: stepName = "helpers.EdgeAt"
8902: edge23 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
8903: stepName = "profile16.ProjectEdge"
8904: profile16.ProjectEdge(edge23)
8905: stepName = "profile16.End"
8906: validation24 = profile16.[End](1)
8907: stepName = "profile16.Visible"
8908: profile16.Visible = False
8909: stepName = "helpers.BodyVolume"
8910: volume26 = BodyVolume(doc)
8911: stepName = "model.ExtrudedProtrusions.AddFinite"
8912: feature25 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 2, 2), 0.005)
8913: stepName = "helpers.CheckFeature"
8914: CheckFeature(doc, feature25, volume26, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "X04b"
8916: stepName = "helpers.BasePlane"
8917: plane1 = BasePlane(doc, "XY")
8918: stepName = "doc.ProfileSets.Add"
8919: ps2 = doc.ProfileSets.Add()
8920: stepName = "ps2.Profiles.Add"
8921: profile3 = ps2.Profiles.Add(plane1)
8922: stepName = "profile3.Lines2d.AddBy2Points"
8923: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
8924: stepName = "profile3.Lines2d.AddBy2Points"
8925: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
8926: stepName = "profile3.Lines2d.AddBy2Points"
8927: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
8928: stepName = "profile3.Lines2d.AddBy2Points"
8929: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
8930: stepName = "profile3.Relations2d.AddKeypoint"
8931: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8932: stepName = "profile3.Relations2d.AddKeypoint"
8933: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8934: stepName = "profile3.Relations2d.AddKeypoint"
8935: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8936: stepName = "profile3.Relations2d.AddKeypoint"
8937: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8938: stepName = "profile3.Relations2d.AddFix"
8939: profile3.Relations2d.AddFix(line4)
8940: stepName = "profile3.Relations2d.AddFix"
8941: profile3.Relations2d.AddFix(line6)
8942: stepName = "profile3.Dimensions.Constraint"
8943: profile3.Dimensions.Constraint = False
8944: stepName = "profile3.Dimensions.AddLength"
8945: dimension8 = profile3.Dimensions.AddLength(line4)
8946: stepName = "profile3.Dimensions.AddLength"
8947: dimension9 = profile3.Dimensions.AddLength(line5)
8948: stepName = "profile3.End"
8949: validation10 = profile3.[End](12)
8950: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
8951: stepName = "profile3.Visible"
8952: profile3.Visible = False
8953: stepName = "helpers.BodyVolume"
8954: volume11 = BodyVolume(doc)
8955: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8956: array150 = TypedArray("Profile", New Object() {profile3})
8957: model = doc.Models.AddFiniteExtrudedProtrusion(1, array150, PlaneSide(plane1, 2, 2), 0.01)
8958: stepName = "helpers.CheckFeature"
8959: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8960: stepName = "model.ExtrudedProtrusions.Item"
8961: feature12 = model.ExtrudedProtrusions.Item(1)
8962: stepName = "helpers.FaceAt"
8963: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
8964: stepName = "doc.RefPlanes.AddParallelByDistance"
8965: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
8966: stepName = "doc.ProfileSets.Add"
8967: ps15 = doc.ProfileSets.Add()
8968: stepName = "ps15.Profiles.Add"
8969: profile16 = ps15.Profiles.Add(plane14)
8970: stepName = "profile16.Lines2d.AddBy2Points"
8971: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.015, 0.01, 0), Coordinate(profile16, -0.005, 0.015, 0.01, 1), Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1))
8972: stepName = "profile16.Dimensions.Constraint"
8973: profile16.Dimensions.Constraint = False
8974: stepName = "profile16.Dimensions.AddLength"
8975: dimension18 = profile16.Dimensions.AddLength(line17)
8976: stepName = "profile16.Lines2d.AddBy2Points"
8977: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1))
8978: stepName = "profile16.Dimensions.Constraint"
8979: profile16.Dimensions.Constraint = False
8980: stepName = "profile16.Dimensions.AddLength"
8981: dimension20 = profile16.Dimensions.AddLength(line19)
8982: stepName = "profile16.Lines2d.AddBy2Points"
8983: line21 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.015, 0.01, 0), Coordinate(profile16, 0.005, 0.015, 0.01, 1))
8984: stepName = "profile16.Dimensions.Constraint"
8985: profile16.Dimensions.Constraint = False
8986: stepName = "profile16.Dimensions.AddLength"
8987: dimension22 = profile16.Dimensions.AddLength(line21)
8988: stepName = "profile16.Relations2d.AddKeypoint"
8989: profile16.Relations2d.AddKeypoint(line17, 1, line19, 0)
8990: stepName = "profile16.Relations2d.AddKeypoint"
8991: profile16.Relations2d.AddKeypoint(line19, 1, line21, 0)
8992: stepName = "profile16.Relations2d.AddFix"
8993: profile16.Relations2d.AddFix(line17)
8994: stepName = "helpers.EdgeAt"
8995: edge23 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
8996: stepName = "profile16.ProjectEdge"
8997: profile16.ProjectEdge(edge23)
8998: stepName = "profile16.End"
8999: validation24 = profile16.[End](1)
9000: stepName = "profile16.Visible"
9001: profile16.Visible = False
9002: stepName = "helpers.BodyVolume"
9003: volume26 = BodyVolume(doc)
9004: stepName = "model.ExtrudedCutouts.AddFinite"
9005: feature25 = model.ExtrudedCutouts.AddFinite(profile16, 1, PlaneSide(plane14, 2, 1), 0.003)
9006: stepName = "helpers.CheckFeature"
9007: CheckFeature(doc, feature25, volume26, "change", "model.ExtrudedCutouts.AddFinite", False)
            Case "X05a"
9009: stepName = "helpers.BasePlane"
9010: plane1 = BasePlane(doc, "XY")
9011: stepName = "doc.ProfileSets.Add"
9012: ps2 = doc.ProfileSets.Add()
9013: stepName = "ps2.Profiles.Add"
9014: profile3 = ps2.Profiles.Add(plane1)
9015: stepName = "profile3.Lines2d.AddBy2Points"
9016: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
9017: stepName = "profile3.Lines2d.AddBy2Points"
9018: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
9019: stepName = "profile3.Lines2d.AddBy2Points"
9020: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
9021: stepName = "profile3.Lines2d.AddBy2Points"
9022: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
9023: stepName = "profile3.Relations2d.AddKeypoint"
9024: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
9025: stepName = "profile3.Relations2d.AddKeypoint"
9026: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
9027: stepName = "profile3.Relations2d.AddKeypoint"
9028: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
9029: stepName = "profile3.Relations2d.AddKeypoint"
9030: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
9031: stepName = "profile3.Relations2d.AddFix"
9032: profile3.Relations2d.AddFix(line4)
9033: stepName = "profile3.Relations2d.AddFix"
9034: profile3.Relations2d.AddFix(line6)
9035: stepName = "profile3.End"
9036: validation8 = profile3.[End](1)
9037: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9038: stepName = "profile3.Visible"
9039: profile3.Visible = False
9040: stepName = "helpers.BodyVolume"
9041: volume9 = BodyVolume(doc)
9042: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9043: array151 = TypedArray("Profile", New Object() {profile3})
9044: model = doc.Models.AddFiniteExtrudedProtrusion(1, array151, PlaneSide(plane1, 2, 2), 0.005)
9045: stepName = "helpers.CheckFeature"
9046: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9047: stepName = "model.ExtrudedProtrusions.Item"
9048: feature10 = model.ExtrudedProtrusions.Item(1)
9049: stepName = "helpers.BasePlane"
9050: plane11 = BasePlane(doc, "XY")
9051: stepName = "doc.ProfileSets.Add"
9052: ps12 = doc.ProfileSets.Add()
9053: stepName = "ps12.Profiles.Add"
9054: profile13 = ps12.Profiles.Add(plane11)
9055: stepName = "profile13.Lines2d.AddBy2Points"
9056: line14 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1))
9057: stepName = "profile13.Lines2d.AddBy2Points"
9058: line15 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1))
9059: stepName = "profile13.Lines2d.AddBy2Points"
9060: line16 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1))
9061: stepName = "profile13.Lines2d.AddBy2Points"
9062: line17 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1))
9063: stepName = "profile13.Relations2d.AddKeypoint"
9064: profile13.Relations2d.AddKeypoint(line14, 1, line15, 0)
9065: stepName = "profile13.Relations2d.AddKeypoint"
9066: profile13.Relations2d.AddKeypoint(line15, 1, line16, 0)
9067: stepName = "profile13.Relations2d.AddKeypoint"
9068: profile13.Relations2d.AddKeypoint(line16, 1, line17, 0)
9069: stepName = "profile13.Relations2d.AddKeypoint"
9070: profile13.Relations2d.AddKeypoint(line17, 1, line14, 0)
9071: stepName = "profile13.Relations2d.AddFix"
9072: profile13.Relations2d.AddFix(line14)
9073: stepName = "profile13.Relations2d.AddFix"
9074: profile13.Relations2d.AddFix(line16)
9075: stepName = "profile13.End"
9076: validation18 = profile13.[End](1)
9077: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
9078: stepName = "profile13.Visible"
9079: profile13.Visible = False
9080: stepName = "helpers.BodyVolume"
9081: volume20 = BodyVolume(doc)
9082: stepName = "model.ExtrudedProtrusions.AddFinite"
9083: feature19 = model.ExtrudedProtrusions.AddFinite(profile13, 1, PlaneSide(plane11, 2, 2), 0.01)
9084: stepName = "helpers.CheckFeature"
9085: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "X05b"
9087: stepName = "helpers.BasePlane"
9088: plane1 = BasePlane(doc, "XY")
9089: stepName = "doc.ProfileSets.Add"
9090: ps2 = doc.ProfileSets.Add()
9091: stepName = "ps2.Profiles.Add"
9092: profile3 = ps2.Profiles.Add(plane1)
9093: stepName = "profile3.Lines2d.AddBy2Points"
9094: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
9095: stepName = "profile3.Lines2d.AddBy2Points"
9096: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
9097: stepName = "profile3.Lines2d.AddBy2Points"
9098: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
9099: stepName = "profile3.Lines2d.AddBy2Points"
9100: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
9101: stepName = "profile3.Relations2d.AddKeypoint"
9102: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
9103: stepName = "profile3.Relations2d.AddKeypoint"
9104: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
9105: stepName = "profile3.Relations2d.AddKeypoint"
9106: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
9107: stepName = "profile3.Relations2d.AddKeypoint"
9108: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
9109: stepName = "profile3.Relations2d.AddFix"
9110: profile3.Relations2d.AddFix(line4)
9111: stepName = "profile3.Relations2d.AddFix"
9112: profile3.Relations2d.AddFix(line6)
9113: stepName = "profile3.End"
9114: validation8 = profile3.[End](1)
9115: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9116: stepName = "profile3.Visible"
9117: profile3.Visible = False
9118: stepName = "helpers.BodyVolume"
9119: volume9 = BodyVolume(doc)
9120: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9121: array152 = TypedArray("Profile", New Object() {profile3})
9122: model = doc.Models.AddFiniteExtrudedProtrusion(1, array152, PlaneSide(plane1, 2, 2), 0.005)
9123: stepName = "helpers.CheckFeature"
9124: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9125: stepName = "model.ExtrudedProtrusions.Item"
9126: feature10 = model.ExtrudedProtrusions.Item(1)
9127: stepName = "helpers.BasePlane"
9128: plane11 = BasePlane(doc, "XY")
9129: stepName = "doc.ProfileSets.Add"
9130: ps12 = doc.ProfileSets.Add()
9131: stepName = "ps12.Profiles.Add"
9132: profile13 = ps12.Profiles.Add(plane11)
9133: stepName = "profile13.Lines2d.AddBy2Points"
9134: line14 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1))
9135: stepName = "profile13.Lines2d.AddBy2Points"
9136: line15 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1))
9137: stepName = "profile13.Lines2d.AddBy2Points"
9138: line16 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1))
9139: stepName = "profile13.Lines2d.AddBy2Points"
9140: line17 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1))
9141: stepName = "profile13.Relations2d.AddKeypoint"
9142: profile13.Relations2d.AddKeypoint(line14, 1, line15, 0)
9143: stepName = "profile13.Relations2d.AddKeypoint"
9144: profile13.Relations2d.AddKeypoint(line15, 1, line16, 0)
9145: stepName = "profile13.Relations2d.AddKeypoint"
9146: profile13.Relations2d.AddKeypoint(line16, 1, line17, 0)
9147: stepName = "profile13.Relations2d.AddKeypoint"
9148: profile13.Relations2d.AddKeypoint(line17, 1, line14, 0)
9149: stepName = "profile13.Relations2d.AddFix"
9150: profile13.Relations2d.AddFix(line14)
9151: stepName = "profile13.Relations2d.AddFix"
9152: profile13.Relations2d.AddFix(line16)
9153: stepName = "profile13.End"
9154: validation18 = profile13.[End](1)
9155: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
9156: stepName = "profile13.Visible"
9157: profile13.Visible = False
9158: stepName = "helpers.BodyVolume"
9159: volume20 = BodyVolume(doc)
9160: stepName = "model.ExtrudedProtrusions.AddFinite"
9161: feature19 = model.ExtrudedProtrusions.AddFinite(profile13, 1, PlaneSide(plane11, 2, 2), 0.015)
9162: stepName = "helpers.CheckFeature"
9163: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "X06a"
9165: stepName = "helpers.BasePlane"
9166: plane1 = BasePlane(doc, "XY")
9167: stepName = "doc.ProfileSets.Add"
9168: ps2 = doc.ProfileSets.Add()
9169: stepName = "ps2.Profiles.Add"
9170: profile3 = ps2.Profiles.Add(plane1)
9171: stepName = "profile3.Lines2d.AddBy2Points"
9172: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
9173: stepName = "profile3.Dimensions.Constraint"
9174: profile3.Dimensions.Constraint = False
9175: stepName = "profile3.Dimensions.AddLength"
9176: dimension5 = profile3.Dimensions.AddLength(line4)
9177: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
9178: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
9179: stepName = "profile3.Dimensions.Constraint"
9180: profile3.Dimensions.Constraint = False
9181: stepName = "profile3.Dimensions.AddCircularDiameter"
9182: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
9183: stepName = "profile3.Relations2d.AddKeypoint"
9184: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
9185: stepName = "profile3.Relations2d.AddFix"
9186: profile3.Relations2d.AddFix(line4)
9187: stepName = "profile3.End"
9188: validation8 = profile3.[End](12)
9189: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9190: stepName = "profile3.Visible"
9191: profile3.Visible = False
9192: stepName = "helpers.BodyVolume"
9193: volume9 = BodyVolume(doc)
9194: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9195: array153 = TypedArray("Profile", New Object() {profile3})
9196: model = doc.Models.AddFiniteExtrudedProtrusion(1, array153, PlaneSide(plane1, 2, 2), 0.005)
9197: stepName = "helpers.CheckFeature"
9198: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9199: stepName = "model.ExtrudedProtrusions.Item"
9200: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X06b"
9202: stepName = "helpers.BasePlane"
9203: plane1 = BasePlane(doc, "XY")
9204: stepName = "doc.ProfileSets.Add"
9205: ps2 = doc.ProfileSets.Add()
9206: stepName = "ps2.Profiles.Add"
9207: profile3 = ps2.Profiles.Add(plane1)
9208: stepName = "profile3.Lines2d.AddBy2Points"
9209: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
9210: stepName = "profile3.Dimensions.Constraint"
9211: profile3.Dimensions.Constraint = False
9212: stepName = "profile3.Dimensions.AddLength"
9213: dimension5 = profile3.Dimensions.AddLength(line4)
9214: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
9215: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, -0.0, -0.0, 0.0, 0), Coordinate(profile3, -0.0, -0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
9216: stepName = "profile3.Dimensions.Constraint"
9217: profile3.Dimensions.Constraint = False
9218: stepName = "profile3.Dimensions.AddCircularDiameter"
9219: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
9220: stepName = "profile3.Relations2d.AddKeypoint"
9221: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
9222: stepName = "profile3.Relations2d.AddFix"
9223: profile3.Relations2d.AddFix(line4)
9224: stepName = "profile3.End"
9225: validation8 = profile3.[End](12)
9226: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9227: stepName = "profile3.Visible"
9228: profile3.Visible = False
9229: stepName = "helpers.BodyVolume"
9230: volume9 = BodyVolume(doc)
9231: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9232: array154 = TypedArray("Profile", New Object() {profile3})
9233: model = doc.Models.AddFiniteExtrudedProtrusion(1, array154, PlaneSide(plane1, 2, 2), 0.005)
9234: stepName = "helpers.CheckFeature"
9235: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9236: stepName = "model.ExtrudedProtrusions.Item"
9237: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X06c"
9239: stepName = "helpers.BasePlane"
9240: plane1 = BasePlane(doc, "XY")
9241: stepName = "doc.ProfileSets.Add"
9242: ps2 = doc.ProfileSets.Add()
9243: stepName = "ps2.Profiles.Add"
9244: profile3 = ps2.Profiles.Add(plane1)
9245: stepName = "profile3.Lines2d.AddBy2Points"
9246: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.005, 0.0, 0), Coordinate(profile3, -0.01, -0.005, 0.0, 1), Coordinate(profile3, 0.01, -0.005, 0.0, 0), Coordinate(profile3, 0.01, -0.005, 0.0, 1))
9247: stepName = "profile3.Dimensions.Constraint"
9248: profile3.Dimensions.Constraint = False
9249: stepName = "profile3.Dimensions.AddLength"
9250: dimension5 = profile3.Dimensions.AddLength(line4)
9251: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
9252: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, -0.005, 0.0, 0), Coordinate(profile3, 0.01, -0.005, 0.0, 1), Coordinate(profile3, 0.01, 0.005, 0.0, 0), Coordinate(profile3, 0.01, 0.005, 0.0, 1))
9253: stepName = "profile3.Dimensions.Constraint"
9254: profile3.Dimensions.Constraint = False
9255: stepName = "profile3.Dimensions.AddCircularDiameter"
9256: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
9257: stepName = "profile3.Lines2d.AddBy2Points"
9258: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.005, 0.0, 0), Coordinate(profile3, 0.01, 0.005, 0.0, 1), Coordinate(profile3, -0.01, 0.005, 0.0, 0), Coordinate(profile3, -0.01, 0.005, 0.0, 1))
9259: stepName = "profile3.Dimensions.Constraint"
9260: profile3.Dimensions.Constraint = False
9261: stepName = "profile3.Dimensions.AddLength"
9262: dimension9 = profile3.Dimensions.AddLength(line8)
9263: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
9264: arc10 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.005, 0.0, 0), Coordinate(profile3, -0.01, 0.005, 0.0, 1), Coordinate(profile3, -0.01, -0.005, 0.0, 0), Coordinate(profile3, -0.01, -0.005, 0.0, 1))
9265: stepName = "profile3.Dimensions.Constraint"
9266: profile3.Dimensions.Constraint = False
9267: stepName = "profile3.Dimensions.AddCircularDiameter"
9268: dimension11 = profile3.Dimensions.AddCircularDiameter(arc10)
9269: stepName = "profile3.Relations2d.AddKeypoint"
9270: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
9271: stepName = "profile3.Relations2d.AddKeypoint"
9272: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
9273: stepName = "profile3.Relations2d.AddKeypoint"
9274: profile3.Relations2d.AddKeypoint(line8, 1, arc10, 1)
9275: stepName = "profile3.Relations2d.AddFix"
9276: profile3.Relations2d.AddFix(line4)
9277: stepName = "profile3.End"
9278: validation12 = profile3.[End](12)
9279: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
9280: stepName = "profile3.Visible"
9281: profile3.Visible = False
9282: stepName = "helpers.BodyVolume"
9283: volume13 = BodyVolume(doc)
9284: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9285: array155 = TypedArray("Profile", New Object() {profile3})
9286: model = doc.Models.AddFiniteExtrudedProtrusion(1, array155, PlaneSide(plane1, 2, 2), 0.005)
9287: stepName = "helpers.CheckFeature"
9288: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9289: stepName = "model.ExtrudedProtrusions.Item"
9290: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X07a"
9292: stepName = "helpers.BasePlane"
9293: plane1 = BasePlane(doc, "XY")
9294: stepName = "doc.ProfileSets.Add"
9295: ps2 = doc.ProfileSets.Add()
9296: stepName = "ps2.Profiles.Add"
9297: profile3 = ps2.Profiles.Add(plane1)
9298: stepName = "profile3.Lines2d.AddBy2Points"
9299: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
9300: stepName = "profile3.Lines2d.AddBy2Points"
9301: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
9302: stepName = "profile3.Lines2d.AddBy2Points"
9303: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
9304: stepName = "profile3.Lines2d.AddBy2Points"
9305: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
9306: stepName = "profile3.Relations2d.AddKeypoint"
9307: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
9308: stepName = "profile3.Relations2d.AddKeypoint"
9309: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
9310: stepName = "profile3.Relations2d.AddKeypoint"
9311: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
9312: stepName = "profile3.Relations2d.AddKeypoint"
9313: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
9314: stepName = "profile3.Relations2d.AddFix"
9315: profile3.Relations2d.AddFix(line4)
9316: stepName = "profile3.Relations2d.AddFix"
9317: profile3.Relations2d.AddFix(line6)
9318: stepName = "profile3.Dimensions.Constraint"
9319: profile3.Dimensions.Constraint = False
9320: stepName = "profile3.Dimensions.AddLength"
9321: dimension8 = profile3.Dimensions.AddLength(line4)
9322: stepName = "profile3.Dimensions.AddLength"
9323: dimension9 = profile3.Dimensions.AddLength(line5)
9324: stepName = "profile3.Lines2d.AddBy2Points"
9325: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
9326: stepName = "profile3.ToggleConstruction"
9327: profile3.ToggleConstruction(line10)
9328: stepName = "profile3.Relations2d.AddFix"
9329: profile3.Relations2d.AddFix(line10)
9330: stepName = "profile3.Lines2d.AddBy2Points"
9331: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
9332: stepName = "profile3.ToggleConstruction"
9333: profile3.ToggleConstruction(line11)
9334: stepName = "profile3.Relations2d.AddFix"
9335: profile3.Relations2d.AddFix(line11)
9336: stepName = "profile3.End"
9337: validation12 = profile3.[End](1)
9338: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
9339: stepName = "profile3.Visible"
9340: profile3.Visible = False
9341: stepName = "helpers.BodyVolume"
9342: volume13 = BodyVolume(doc)
9343: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9344: array156 = TypedArray("Profile", New Object() {profile3})
9345: model = doc.Models.AddFiniteExtrudedProtrusion(1, array156, PlaneSide(plane1, 2, 2), 0.01)
9346: stepName = "helpers.CheckFeature"
9347: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9348: stepName = "model.ExtrudedProtrusions.Item"
9349: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X07b"
9351: stepName = "helpers.BasePlane"
9352: plane1 = BasePlane(doc, "XY")
9353: stepName = "doc.ProfileSets.Add"
9354: ps2 = doc.ProfileSets.Add()
9355: stepName = "ps2.Profiles.Add"
9356: profile3 = ps2.Profiles.Add(plane1)
9357: stepName = "profile3.Lines2d.AddBy2Points"
9358: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
9359: stepName = "profile3.Lines2d.AddBy2Points"
9360: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
9361: stepName = "profile3.Lines2d.AddBy2Points"
9362: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
9363: stepName = "profile3.Lines2d.AddBy2Points"
9364: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
9365: stepName = "profile3.Relations2d.AddKeypoint"
9366: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
9367: stepName = "profile3.Relations2d.AddKeypoint"
9368: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
9369: stepName = "profile3.Relations2d.AddKeypoint"
9370: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
9371: stepName = "profile3.Relations2d.AddKeypoint"
9372: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
9373: stepName = "profile3.Relations2d.AddFix"
9374: profile3.Relations2d.AddFix(line4)
9375: stepName = "profile3.Relations2d.AddFix"
9376: profile3.Relations2d.AddFix(line6)
9377: stepName = "profile3.End"
9378: validation8 = profile3.[End](1)
9379: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9380: stepName = "profile3.Visible"
9381: profile3.Visible = False
9382: stepName = "helpers.BodyVolume"
9383: volume9 = BodyVolume(doc)
9384: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9385: array157 = TypedArray("Profile", New Object() {profile3})
9386: model = doc.Models.AddFiniteExtrudedProtrusion(1, array157, PlaneSide(plane1, 2, 2), 0.01)
9387: stepName = "helpers.CheckFeature"
9388: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9389: stepName = "model.ExtrudedProtrusions.Item"
9390: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X08a"
9392: stepName = "helpers.BasePlane"
9393: plane1 = BasePlane(doc, "XY")
9394: stepName = "doc.ProfileSets.Add"
9395: ps2 = doc.ProfileSets.Add()
9396: stepName = "ps2.Profiles.Add"
9397: profile3 = ps2.Profiles.Add(plane1)
9398: stepName = "profile3.Lines2d.AddBy2Points"
9399: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
9400: stepName = "profile3.Dimensions.Constraint"
9401: profile3.Dimensions.Constraint = False
9402: stepName = "profile3.Dimensions.AddLength"
9403: dimension5 = profile3.Dimensions.AddLength(line4)
9404: stepName = "profile3.Lines2d.AddBy2Points"
9405: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.012, 0.0, 0), Coordinate(profile3, 0.01, 0.012, 0.0, 1))
9406: stepName = "profile3.Dimensions.Constraint"
9407: profile3.Dimensions.Constraint = False
9408: stepName = "profile3.Dimensions.AddLength"
9409: dimension7 = profile3.Dimensions.AddLength(line6)
9410: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
9411: arc8 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.007, 0.012, 0.0, 0), Coordinate(profile3, 0.007, 0.012, 0.0, 1), Coordinate(profile3, 0.01, 0.012, 0.0, 0), Coordinate(profile3, 0.01, 0.012, 0.0, 1), Coordinate(profile3, 0.007, 0.015, 0.0, 0), Coordinate(profile3, 0.007, 0.015, 0.0, 1))
9412: stepName = "profile3.Dimensions.Constraint"
9413: profile3.Dimensions.Constraint = False
9414: stepName = "profile3.Dimensions.AddCircularDiameter"
9415: dimension9 = profile3.Dimensions.AddCircularDiameter(arc8)
9416: stepName = "profile3.Lines2d.AddBy2Points"
9417: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.007, 0.015, 0.0, 0), Coordinate(profile3, 0.007, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
9418: stepName = "profile3.Dimensions.Constraint"
9419: profile3.Dimensions.Constraint = False
9420: stepName = "profile3.Dimensions.AddLength"
9421: dimension11 = profile3.Dimensions.AddLength(line10)
9422: stepName = "profile3.Lines2d.AddBy2Points"
9423: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
9424: stepName = "profile3.Dimensions.Constraint"
9425: profile3.Dimensions.Constraint = False
9426: stepName = "profile3.Dimensions.AddLength"
9427: dimension13 = profile3.Dimensions.AddLength(line12)
9428: stepName = "profile3.Relations2d.AddKeypoint"
9429: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
9430: stepName = "profile3.Relations2d.AddKeypoint"
9431: profile3.Relations2d.AddKeypoint(line6, 1, arc8, 1)
9432: stepName = "profile3.Relations2d.AddKeypoint"
9433: profile3.Relations2d.AddKeypoint(arc8, 2, line10, 0)
9434: stepName = "profile3.Relations2d.AddKeypoint"
9435: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
9436: stepName = "profile3.Relations2d.AddFix"
9437: profile3.Relations2d.AddFix(line4)
9438: stepName = "profile3.End"
9439: validation14 = profile3.[End](12)
9440: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
9441: stepName = "profile3.Visible"
9442: profile3.Visible = False
9443: stepName = "helpers.BodyVolume"
9444: volume15 = BodyVolume(doc)
9445: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9446: array158 = TypedArray("Profile", New Object() {profile3})
9447: model = doc.Models.AddFiniteExtrudedProtrusion(1, array158, PlaneSide(plane1, 2, 2), 0.01)
9448: stepName = "helpers.CheckFeature"
9449: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9450: stepName = "model.ExtrudedProtrusions.Item"
9451: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "X08b"
9453: stepName = "helpers.BasePlane"
9454: plane1 = BasePlane(doc, "XY")
9455: stepName = "doc.ProfileSets.Add"
9456: ps2 = doc.ProfileSets.Add()
9457: stepName = "ps2.Profiles.Add"
9458: profile3 = ps2.Profiles.Add(plane1)
9459: stepName = "profile3.Lines2d.AddBy2Points"
9460: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
9461: stepName = "profile3.Dimensions.Constraint"
9462: profile3.Dimensions.Constraint = False
9463: stepName = "profile3.Dimensions.AddLength"
9464: dimension5 = profile3.Dimensions.AddLength(line4)
9465: stepName = "profile3.Lines2d.AddBy2Points"
9466: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
9467: stepName = "profile3.Dimensions.Constraint"
9468: profile3.Dimensions.Constraint = False
9469: stepName = "profile3.Dimensions.AddLength"
9470: dimension7 = profile3.Dimensions.AddLength(line6)
9471: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
9472: arc8 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.005, 0.01, 0.0, 0), Coordinate(profile3, 0.005, 0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, 0.005, 0.015, 0.0, 0), Coordinate(profile3, 0.005, 0.015, 0.0, 1))
9473: stepName = "profile3.Dimensions.Constraint"
9474: profile3.Dimensions.Constraint = False
9475: stepName = "profile3.Dimensions.AddCircularDiameter"
9476: dimension9 = profile3.Dimensions.AddCircularDiameter(arc8)
9477: stepName = "profile3.Lines2d.AddBy2Points"
9478: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.015, 0.0, 0), Coordinate(profile3, 0.005, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
9479: stepName = "profile3.Dimensions.Constraint"
9480: profile3.Dimensions.Constraint = False
9481: stepName = "profile3.Dimensions.AddLength"
9482: dimension11 = profile3.Dimensions.AddLength(line10)
9483: stepName = "profile3.Lines2d.AddBy2Points"
9484: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
9485: stepName = "profile3.Dimensions.Constraint"
9486: profile3.Dimensions.Constraint = False
9487: stepName = "profile3.Dimensions.AddLength"
9488: dimension13 = profile3.Dimensions.AddLength(line12)
9489: stepName = "profile3.Relations2d.AddKeypoint"
9490: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
9491: stepName = "profile3.Relations2d.AddKeypoint"
9492: profile3.Relations2d.AddKeypoint(line6, 1, arc8, 1)
9493: stepName = "profile3.Relations2d.AddKeypoint"
9494: profile3.Relations2d.AddKeypoint(arc8, 2, line10, 0)
9495: stepName = "profile3.Relations2d.AddKeypoint"
9496: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
9497: stepName = "profile3.Relations2d.AddFix"
9498: profile3.Relations2d.AddFix(line4)
9499: stepName = "profile3.End"
9500: validation14 = profile3.[End](12)
9501: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
9502: stepName = "profile3.Visible"
9503: profile3.Visible = False
9504: stepName = "helpers.BodyVolume"
9505: volume15 = BodyVolume(doc)
9506: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9507: array159 = TypedArray("Profile", New Object() {profile3})
9508: model = doc.Models.AddFiniteExtrudedProtrusion(1, array159, PlaneSide(plane1, 2, 2), 0.01)
9509: stepName = "helpers.CheckFeature"
9510: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9511: stepName = "model.ExtrudedProtrusions.Item"
9512: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "X09a"
9514: stepName = "helpers.BasePlane"
9515: plane1 = BasePlane(doc, "XY")
9516: stepName = "doc.ProfileSets.Add"
9517: ps2 = doc.ProfileSets.Add()
9518: stepName = "ps2.Profiles.Add"
9519: profile3 = ps2.Profiles.Add(plane1)
9520: stepName = "profile3.BSplineCurves2d.AddByPointsWithCloseOption"
9521: array160 = TypedArray("Double", New Object() {Coordinate(profile3, -0.02, 0.0, 0.0, 0), Coordinate(profile3, -0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.0, -0.01, 0.0, 0), Coordinate(profile3, 0.0, -0.01, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1)})
9522: spline4 = profile3.BSplineCurves2d.AddByPointsWithCloseOption(4, 4, array160, True)
9523: stepName = "profile3.End"
9524: validation5 = profile3.[End](12)
9525: If CInt(validation5) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation5))
9526: stepName = "profile3.Visible"
9527: profile3.Visible = False
9528: stepName = "helpers.BodyVolume"
9529: volume6 = BodyVolume(doc)
9530: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9531: array161 = TypedArray("Profile", New Object() {profile3})
9532: model = doc.Models.AddFiniteExtrudedProtrusion(1, array161, PlaneSide(plane1, 2, 2), 0.005)
9533: stepName = "helpers.CheckFeature"
9534: CheckFeature(doc, model, volume6, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9535: stepName = "model.ExtrudedProtrusions.Item"
9536: feature7 = model.ExtrudedProtrusions.Item(1)
            Case "X10a"
9538: stepName = "helpers.BasePlane"
9539: plane1 = BasePlane(doc, "XY")
9540: stepName = "doc.ProfileSets.Add"
9541: ps2 = doc.ProfileSets.Add()
9542: stepName = "ps2.Profiles.Add"
9543: profile3 = ps2.Profiles.Add(plane1)
9544: stepName = "profile3.Circles2d.AddByCenterRadius"
9545: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
9546: stepName = "profile3.Relations2d.AddFix"
9547: profile3.Relations2d.AddFix(circle4)
9548: stepName = "profile3.Dimensions.Constraint"
9549: profile3.Dimensions.Constraint = False
9550: stepName = "profile3.Dimensions.AddCircularDiameter"
9551: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
9552: stepName = "profile3.Lines2d.AddBy2Points"
9553: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
9554: stepName = "profile3.SetAxisOfRevolution"
9555: axis7 = profile3.SetAxisOfRevolution(axisline6)
9556: stepName = "profile3.End"
9557: validation8 = profile3.[End](12)
9558: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9559: stepName = "profile3.Visible"
9560: profile3.Visible = False
9561: stepName = "helpers.BodyVolume"
9562: volume9 = BodyVolume(doc)
9563: stepName = "doc.Models.AddFiniteBaseHelix"
9564: array162 = TypedArray("Profile", New Object() {profile3})
9565: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array162, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
9566: stepName = "helpers.CheckFeature"
9567: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10b"
9569: stepName = "helpers.BasePlane"
9570: plane1 = BasePlane(doc, "XY")
9571: stepName = "doc.ProfileSets.Add"
9572: ps2 = doc.ProfileSets.Add()
9573: stepName = "ps2.Profiles.Add"
9574: profile3 = ps2.Profiles.Add(plane1)
9575: stepName = "profile3.Circles2d.AddByCenterRadius"
9576: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
9577: stepName = "profile3.Relations2d.AddFix"
9578: profile3.Relations2d.AddFix(circle4)
9579: stepName = "profile3.Dimensions.Constraint"
9580: profile3.Dimensions.Constraint = False
9581: stepName = "profile3.Dimensions.AddCircularDiameter"
9582: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
9583: stepName = "profile3.Lines2d.AddBy2Points"
9584: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
9585: stepName = "profile3.SetAxisOfRevolution"
9586: axis7 = profile3.SetAxisOfRevolution(axisline6)
9587: stepName = "profile3.End"
9588: validation8 = profile3.[End](12)
9589: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9590: stepName = "profile3.Visible"
9591: profile3.Visible = False
9592: stepName = "helpers.BodyVolume"
9593: volume9 = BodyVolume(doc)
9594: stepName = "doc.Models.AddFiniteBaseHelix"
9595: array163 = TypedArray("Profile", New Object() {profile3})
9596: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igEnd"), 1, array163, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
9597: stepName = "helpers.CheckFeature"
9598: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10c"
9600: stepName = "helpers.BasePlane"
9601: plane1 = BasePlane(doc, "XY")
9602: stepName = "doc.ProfileSets.Add"
9603: ps2 = doc.ProfileSets.Add()
9604: stepName = "ps2.Profiles.Add"
9605: profile3 = ps2.Profiles.Add(plane1)
9606: stepName = "profile3.Circles2d.AddByCenterRadius"
9607: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
9608: stepName = "profile3.Relations2d.AddFix"
9609: profile3.Relations2d.AddFix(circle4)
9610: stepName = "profile3.Dimensions.Constraint"
9611: profile3.Dimensions.Constraint = False
9612: stepName = "profile3.Dimensions.AddCircularDiameter"
9613: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
9614: stepName = "profile3.Lines2d.AddBy2Points"
9615: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
9616: stepName = "profile3.SetAxisOfRevolution"
9617: axis7 = profile3.SetAxisOfRevolution(axisline6)
9618: stepName = "profile3.End"
9619: validation8 = profile3.[End](12)
9620: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9621: stepName = "profile3.Visible"
9622: profile3.Visible = False
9623: stepName = "helpers.BodyVolume"
9624: volume9 = BodyVolume(doc)
9625: stepName = "doc.Models.AddFiniteBaseHelix"
9626: array164 = TypedArray("Profile", New Object() {profile3})
9627: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array164, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igLeft"))
9628: stepName = "helpers.CheckFeature"
9629: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10d"
9631: stepName = "helpers.BasePlane"
9632: plane1 = BasePlane(doc, "XY")
9633: stepName = "doc.ProfileSets.Add"
9634: ps2 = doc.ProfileSets.Add()
9635: stepName = "ps2.Profiles.Add"
9636: profile3 = ps2.Profiles.Add(plane1)
9637: stepName = "profile3.Circles2d.AddByCenterRadius"
9638: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
9639: stepName = "profile3.Relations2d.AddFix"
9640: profile3.Relations2d.AddFix(circle4)
9641: stepName = "profile3.Dimensions.Constraint"
9642: profile3.Dimensions.Constraint = False
9643: stepName = "profile3.Dimensions.AddCircularDiameter"
9644: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
9645: stepName = "profile3.Lines2d.AddBy2Points"
9646: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
9647: stepName = "profile3.SetAxisOfRevolution"
9648: axis7 = profile3.SetAxisOfRevolution(axisline6)
9649: stepName = "profile3.End"
9650: validation8 = profile3.[End](12)
9651: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9652: stepName = "profile3.Visible"
9653: profile3.Visible = False
9654: stepName = "helpers.BodyVolume"
9655: volume9 = BodyVolume(doc)
9656: stepName = "doc.Models.AddFiniteBaseHelix"
9657: array165 = TypedArray("Profile", New Object() {profile3})
9658: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array165, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
9659: stepName = "helpers.CheckFeature"
9660: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10e"
9662: stepName = "helpers.BasePlane"
9663: plane1 = BasePlane(doc, "XY")
9664: stepName = "doc.ProfileSets.Add"
9665: ps2 = doc.ProfileSets.Add()
9666: stepName = "ps2.Profiles.Add"
9667: profile3 = ps2.Profiles.Add(plane1)
9668: stepName = "profile3.Circles2d.AddByCenterRadius"
9669: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
9670: stepName = "profile3.Relations2d.AddFix"
9671: profile3.Relations2d.AddFix(circle4)
9672: stepName = "profile3.Dimensions.Constraint"
9673: profile3.Dimensions.Constraint = False
9674: stepName = "profile3.Dimensions.AddCircularDiameter"
9675: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
9676: stepName = "profile3.Lines2d.AddBy2Points"
9677: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
9678: stepName = "profile3.SetAxisOfRevolution"
9679: axis7 = profile3.SetAxisOfRevolution(axisline6)
9680: stepName = "profile3.End"
9681: validation8 = profile3.[End](12)
9682: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9683: stepName = "profile3.Visible"
9684: profile3.Visible = False
9685: stepName = "helpers.BodyVolume"
9686: volume9 = BodyVolume(doc)
9687: stepName = "doc.Models.AddFiniteBaseHelix"
9688: array166 = TypedArray("Profile", New Object() {profile3})
9689: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array166, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4.0, ApiConstant("FeaturePropertyConstants", "igRight"))
9690: stepName = "helpers.CheckFeature"
9691: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10g"
9693: stepName = "helpers.BasePlane"
9694: plane1 = BasePlane(doc, "XY")
9695: stepName = "doc.ProfileSets.Add"
9696: ps2 = doc.ProfileSets.Add()
9697: stepName = "ps2.Profiles.Add"
9698: profile3 = ps2.Profiles.Add(plane1)
9699: stepName = "profile3.Circles2d.AddByCenterRadius"
9700: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.008, -0.006, 0.0, 0), Coordinate(profile3, 0.008, -0.006, 0.0, 1), 0.001)
9701: stepName = "profile3.Relations2d.AddFix"
9702: profile3.Relations2d.AddFix(circle4)
9703: stepName = "profile3.Dimensions.Constraint"
9704: profile3.Dimensions.Constraint = False
9705: stepName = "profile3.Dimensions.AddCircularDiameter"
9706: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
9707: stepName = "profile3.Lines2d.AddBy2Points"
9708: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.04, 0.0, 0), Coordinate(profile3, 0.03, 0.04, 0.0, 1))
9709: stepName = "profile3.ToggleConstruction"
9710: profile3.ToggleConstruction(line6)
9711: stepName = "profile3.Relations2d.AddFix"
9712: profile3.Relations2d.AddFix(line6)
9713: stepName = "profile3.SetAxisOfRevolution"
9714: axis7 = profile3.SetAxisOfRevolution(line6)
9715: stepName = "profile3.End"
9716: validation8 = profile3.[End](1)
9717: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9718: stepName = "profile3.Visible"
9719: profile3.Visible = False
9720: stepName = "helpers.BodyVolume"
9721: volume9 = BodyVolume(doc)
9722: stepName = "doc.Models.AddFiniteBaseHelix"
9723: array167 = TypedArray("Profile", New Object() {profile3})
9724: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array167, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
9725: stepName = "helpers.CheckFeature"
9726: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X11a"
9728: stepName = "helpers.BasePlane"
9729: plane1 = BasePlane(doc, "XY")
9730: stepName = "doc.ProfileSets.Add"
9731: ps2 = doc.ProfileSets.Add()
9732: stepName = "ps2.Profiles.Add"
9733: profile3 = ps2.Profiles.Add(plane1)
9734: stepName = "profile3.Lines2d.AddBy2Points"
9735: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
9736: stepName = "profile3.Dimensions.Constraint"
9737: profile3.Dimensions.Constraint = False
9738: stepName = "profile3.Dimensions.AddLength"
9739: dimension5 = profile3.Dimensions.AddLength(line4)
9740: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
9741: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
9742: stepName = "profile3.Dimensions.Constraint"
9743: profile3.Dimensions.Constraint = False
9744: stepName = "profile3.Dimensions.AddCircularDiameter"
9745: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
9746: stepName = "profile3.Relations2d.AddKeypoint"
9747: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
9748: stepName = "profile3.Relations2d.AddFix"
9749: profile3.Relations2d.AddFix(line4)
9750: stepName = "profile3.End"
9751: validation8 = profile3.[End](12)
9752: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9753: stepName = "profile3.Visible"
9754: profile3.Visible = False
9755: stepName = "helpers.BodyVolume"
9756: volume9 = BodyVolume(doc)
9757: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9758: array168 = TypedArray("Profile", New Object() {profile3})
9759: model = doc.Models.AddFiniteExtrudedProtrusion(1, array168, PlaneSide(plane1, 2, 2), 0.03)
9760: stepName = "helpers.CheckFeature"
9761: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9762: stepName = "model.ExtrudedProtrusions.Item"
9763: feature10 = model.ExtrudedProtrusions.Item(1)
9764: stepName = "helpers.BasePlane"
9765: plane11 = BasePlane(doc, "XZ")
9766: stepName = "doc.RefPlanes.AddParallelByDistance"
9767: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 1, 2))
9768: stepName = "doc.ProfileSets.Add"
9769: ps13 = doc.ProfileSets.Add()
9770: stepName = "ps13.Profiles.Add"
9771: profile14 = ps13.Profiles.Add(plane12)
9772: stepName = "profile14.Lines2d.AddBy2Points"
9773: line15 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1))
9774: stepName = "profile14.Lines2d.AddBy2Points"
9775: line16 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1))
9776: stepName = "profile14.Lines2d.AddBy2Points"
9777: line17 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1))
9778: stepName = "profile14.Lines2d.AddBy2Points"
9779: line18 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1))
9780: stepName = "profile14.Relations2d.AddKeypoint"
9781: profile14.Relations2d.AddKeypoint(line15, 1, line16, 0)
9782: stepName = "profile14.Relations2d.AddKeypoint"
9783: profile14.Relations2d.AddKeypoint(line16, 1, line17, 0)
9784: stepName = "profile14.Relations2d.AddKeypoint"
9785: profile14.Relations2d.AddKeypoint(line17, 1, line18, 0)
9786: stepName = "profile14.Relations2d.AddKeypoint"
9787: profile14.Relations2d.AddKeypoint(line18, 1, line15, 0)
9788: stepName = "profile14.Relations2d.AddFix"
9789: profile14.Relations2d.AddFix(line15)
9790: stepName = "profile14.Relations2d.AddFix"
9791: profile14.Relations2d.AddFix(line17)
9792: stepName = "profile14.Dimensions.Constraint"
9793: profile14.Dimensions.Constraint = False
9794: stepName = "profile14.Dimensions.AddLength"
9795: dimension19 = profile14.Dimensions.AddLength(line15)
9796: stepName = "profile14.Dimensions.AddLength"
9797: dimension20 = profile14.Dimensions.AddLength(line16)
9798: stepName = "profile14.End"
9799: validation21 = profile14.[End](12)
9800: If CInt(validation21) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation21))
9801: stepName = "profile14.Visible"
9802: profile14.Visible = False
9803: stepName = "helpers.FaceAt"
9804: face23 = FaceAt(model, 0.0, 0.01, 0.015, 0, 1, 0)
9805: stepName = "helpers.FromToFace"
9806: feature22 = FromToFace(model, "ExtrudedProtrusions", profile14, plane12, face23, PlaneSide(plane12, 1, 1))
            Case "X11b"
9808: stepName = "helpers.BasePlane"
9809: plane1 = BasePlane(doc, "XY")
9810: stepName = "doc.ProfileSets.Add"
9811: ps2 = doc.ProfileSets.Add()
9812: stepName = "ps2.Profiles.Add"
9813: profile3 = ps2.Profiles.Add(plane1)
9814: stepName = "profile3.Lines2d.AddBy2Points"
9815: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
9816: stepName = "profile3.Dimensions.Constraint"
9817: profile3.Dimensions.Constraint = False
9818: stepName = "profile3.Dimensions.AddLength"
9819: dimension5 = profile3.Dimensions.AddLength(line4)
9820: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
9821: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
9822: stepName = "profile3.Dimensions.Constraint"
9823: profile3.Dimensions.Constraint = False
9824: stepName = "profile3.Dimensions.AddCircularDiameter"
9825: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
9826: stepName = "profile3.Relations2d.AddKeypoint"
9827: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
9828: stepName = "profile3.Relations2d.AddFix"
9829: profile3.Relations2d.AddFix(line4)
9830: stepName = "profile3.End"
9831: validation8 = profile3.[End](12)
9832: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9833: stepName = "profile3.Visible"
9834: profile3.Visible = False
9835: stepName = "helpers.BodyVolume"
9836: volume9 = BodyVolume(doc)
9837: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9838: array169 = TypedArray("Profile", New Object() {profile3})
9839: model = doc.Models.AddFiniteExtrudedProtrusion(1, array169, PlaneSide(plane1, 2, 2), 0.03)
9840: stepName = "helpers.CheckFeature"
9841: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9842: stepName = "model.ExtrudedProtrusions.Item"
9843: feature10 = model.ExtrudedProtrusions.Item(1)
9844: stepName = "helpers.BasePlane"
9845: plane11 = BasePlane(doc, "XZ")
9846: stepName = "doc.RefPlanes.AddParallelByDistance"
9847: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 1, 2))
9848: stepName = "doc.ProfileSets.Add"
9849: ps13 = doc.ProfileSets.Add()
9850: stepName = "ps13.Profiles.Add"
9851: profile14 = ps13.Profiles.Add(plane12)
9852: stepName = "profile14.Lines2d.AddBy2Points"
9853: line15 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1))
9854: stepName = "profile14.Lines2d.AddBy2Points"
9855: line16 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1))
9856: stepName = "profile14.Lines2d.AddBy2Points"
9857: line17 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1))
9858: stepName = "profile14.Lines2d.AddBy2Points"
9859: line18 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1))
9860: stepName = "profile14.Relations2d.AddKeypoint"
9861: profile14.Relations2d.AddKeypoint(line15, 1, line16, 0)
9862: stepName = "profile14.Relations2d.AddKeypoint"
9863: profile14.Relations2d.AddKeypoint(line16, 1, line17, 0)
9864: stepName = "profile14.Relations2d.AddKeypoint"
9865: profile14.Relations2d.AddKeypoint(line17, 1, line18, 0)
9866: stepName = "profile14.Relations2d.AddKeypoint"
9867: profile14.Relations2d.AddKeypoint(line18, 1, line15, 0)
9868: stepName = "profile14.Relations2d.AddFix"
9869: profile14.Relations2d.AddFix(line15)
9870: stepName = "profile14.Relations2d.AddFix"
9871: profile14.Relations2d.AddFix(line17)
9872: stepName = "profile14.Dimensions.Constraint"
9873: profile14.Dimensions.Constraint = False
9874: stepName = "profile14.Dimensions.AddLength"
9875: dimension19 = profile14.Dimensions.AddLength(line15)
9876: stepName = "profile14.Dimensions.AddLength"
9877: dimension20 = profile14.Dimensions.AddLength(line16)
9878: stepName = "profile14.End"
9879: validation21 = profile14.[End](12)
9880: If CInt(validation21) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation21))
9881: stepName = "profile14.Visible"
9882: profile14.Visible = False
9883: stepName = "helpers.FaceAt"
9884: face23 = FaceAt(model, 0.0, 0.0, 0.015, 0, -1, 0)
9885: stepName = "helpers.FromToFace"
9886: feature22 = FromToFace(model, "ExtrudedProtrusions", profile14, plane12, face23, PlaneSide(plane12, 1, 1))
            Case "X12a"
9888: stepName = "helpers.BasePlane"
9889: plane1 = BasePlane(doc, "XY")
9890: stepName = "doc.ProfileSets.Add"
9891: ps2 = doc.ProfileSets.Add()
9892: stepName = "ps2.Profiles.Add"
9893: profile3 = ps2.Profiles.Add(plane1)
9894: stepName = "profile3.Lines2d.AddBy2Points"
9895: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
9896: stepName = "profile3.Lines2d.AddBy2Points"
9897: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
9898: stepName = "profile3.Lines2d.AddBy2Points"
9899: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
9900: stepName = "profile3.Lines2d.AddBy2Points"
9901: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
9902: stepName = "profile3.Relations2d.AddKeypoint"
9903: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
9904: stepName = "profile3.Relations2d.AddKeypoint"
9905: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
9906: stepName = "profile3.Relations2d.AddKeypoint"
9907: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
9908: stepName = "profile3.Relations2d.AddKeypoint"
9909: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
9910: stepName = "profile3.Relations2d.AddFix"
9911: profile3.Relations2d.AddFix(line4)
9912: stepName = "profile3.Relations2d.AddFix"
9913: profile3.Relations2d.AddFix(line6)
9914: stepName = "profile3.Dimensions.Constraint"
9915: profile3.Dimensions.Constraint = False
9916: stepName = "profile3.Dimensions.AddLength"
9917: dimension8 = profile3.Dimensions.AddLength(line4)
9918: stepName = "profile3.Dimensions.AddLength"
9919: dimension9 = profile3.Dimensions.AddLength(line5)
9920: stepName = "profile3.End"
9921: validation10 = profile3.[End](12)
9922: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
9923: stepName = "profile3.Visible"
9924: profile3.Visible = False
9925: stepName = "helpers.BodyVolume"
9926: volume11 = BodyVolume(doc)
9927: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9928: array170 = TypedArray("Profile", New Object() {profile3})
9929: model = doc.Models.AddFiniteExtrudedProtrusion(1, array170, PlaneSide(plane1, 2, 2), 0.005)
9930: stepName = "helpers.CheckFeature"
9931: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9932: stepName = "model.ExtrudedProtrusions.Item"
9933: feature12 = model.ExtrudedProtrusions.Item(1)
9934: stepName = "helpers.FaceAt"
9935: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
9936: stepName = "doc.RefPlanes.AddParallelByDistance"
9937: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
9938: stepName = "doc.ProfileSets.Add"
9939: ps15 = doc.ProfileSets.Add()
9940: stepName = "ps15.Profiles.Add"
9941: profile16 = ps15.Profiles.Add(plane14)
9942: stepName = "profile16.Holes2d.Add"
9943: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
9944: stepName = "profile16.End"
9945: validation18 = profile16.[End](1)
9946: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
9947: stepName = "profile16.Visible"
9948: profile16.Visible = False
9949: stepName = "doc.HoleDataCollection.Add"
9950: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
9951: stepName = "helpers.BodyVolume"
9952: volume21 = BodyVolume(doc)
9953: stepName = "model.Holes.AddThroughAll"
9954: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
9955: stepName = "helpers.CheckFeature"
9956: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
9957: stepName = "helpers.BasePlane"
9958: plane22 = BasePlane(doc, "XY")
9959: stepName = "helpers.BodyVolume"
9960: volume24 = BodyVolume(doc)
9961: stepName = "model.Patterns.AddByRectangular"
9962: array171 = TypedArray("Hole", New Object() {hole20})
9963: pattern23 = model.Patterns.AddByRectangular(1, array171, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
9964: stepName = "helpers.CheckFeature"
9965: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "X12b"
9967: stepName = "helpers.BasePlane"
9968: plane1 = BasePlane(doc, "XY")
9969: stepName = "doc.ProfileSets.Add"
9970: ps2 = doc.ProfileSets.Add()
9971: stepName = "ps2.Profiles.Add"
9972: profile3 = ps2.Profiles.Add(plane1)
9973: stepName = "profile3.Lines2d.AddBy2Points"
9974: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
9975: stepName = "profile3.Lines2d.AddBy2Points"
9976: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
9977: stepName = "profile3.Lines2d.AddBy2Points"
9978: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
9979: stepName = "profile3.Lines2d.AddBy2Points"
9980: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
9981: stepName = "profile3.Relations2d.AddKeypoint"
9982: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
9983: stepName = "profile3.Relations2d.AddKeypoint"
9984: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
9985: stepName = "profile3.Relations2d.AddKeypoint"
9986: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
9987: stepName = "profile3.Relations2d.AddKeypoint"
9988: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
9989: stepName = "profile3.Relations2d.AddFix"
9990: profile3.Relations2d.AddFix(line4)
9991: stepName = "profile3.Relations2d.AddFix"
9992: profile3.Relations2d.AddFix(line6)
9993: stepName = "profile3.Dimensions.Constraint"
9994: profile3.Dimensions.Constraint = False
9995: stepName = "profile3.Dimensions.AddLength"
9996: dimension8 = profile3.Dimensions.AddLength(line4)
9997: stepName = "profile3.Dimensions.AddLength"
9998: dimension9 = profile3.Dimensions.AddLength(line5)
9999: stepName = "profile3.End"
10000: validation10 = profile3.[End](12)
10001: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10002: stepName = "profile3.Visible"
10003: profile3.Visible = False
10004: stepName = "helpers.BodyVolume"
10005: volume11 = BodyVolume(doc)
10006: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10007: array172 = TypedArray("Profile", New Object() {profile3})
10008: model = doc.Models.AddFiniteExtrudedProtrusion(1, array172, PlaneSide(plane1, 2, 2), 0.005)
10009: stepName = "helpers.CheckFeature"
10010: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10011: stepName = "model.ExtrudedProtrusions.Item"
10012: feature12 = model.ExtrudedProtrusions.Item(1)
10013: stepName = "helpers.FaceAt"
10014: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
10015: stepName = "doc.RefPlanes.AddParallelByDistance"
10016: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
10017: stepName = "doc.ProfileSets.Add"
10018: ps15 = doc.ProfileSets.Add()
10019: stepName = "ps15.Profiles.Add"
10020: profile16 = ps15.Profiles.Add(plane14)
10021: stepName = "profile16.Holes2d.Add"
10022: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
10023: stepName = "profile16.End"
10024: validation18 = profile16.[End](1)
10025: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
10026: stepName = "profile16.Visible"
10027: profile16.Visible = False
10028: stepName = "doc.HoleDataCollection.Add"
10029: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
10030: stepName = "helpers.BodyVolume"
10031: volume21 = BodyVolume(doc)
10032: stepName = "model.Holes.AddThroughAll"
10033: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
10034: stepName = "helpers.CheckFeature"
10035: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
10036: stepName = "helpers.BasePlane"
10037: plane22 = BasePlane(doc, "XY")
10038: stepName = "helpers.BodyVolume"
10039: volume24 = BodyVolume(doc)
10040: stepName = "model.Patterns.AddByRectangular"
10041: array173 = TypedArray("Hole", New Object() {hole20})
10042: pattern23 = model.Patterns.AddByRectangular(1, array173, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 5)
10043: stepName = "helpers.CheckFeature"
10044: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
10045: stepName = "helpers.CheckHolePattern"
10046: CheckHolePattern(model, 0.004, -0.02, 0.0, 0.0, 0.01)
            Case "X12c"
10048: stepName = "helpers.BasePlane"
10049: plane1 = BasePlane(doc, "XY")
10050: stepName = "doc.ProfileSets.Add"
10051: ps2 = doc.ProfileSets.Add()
10052: stepName = "ps2.Profiles.Add"
10053: profile3 = ps2.Profiles.Add(plane1)
10054: stepName = "profile3.Lines2d.AddBy2Points"
10055: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
10056: stepName = "profile3.Lines2d.AddBy2Points"
10057: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
10058: stepName = "profile3.Lines2d.AddBy2Points"
10059: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
10060: stepName = "profile3.Lines2d.AddBy2Points"
10061: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
10062: stepName = "profile3.Relations2d.AddKeypoint"
10063: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10064: stepName = "profile3.Relations2d.AddKeypoint"
10065: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10066: stepName = "profile3.Relations2d.AddKeypoint"
10067: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10068: stepName = "profile3.Relations2d.AddKeypoint"
10069: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10070: stepName = "profile3.Relations2d.AddFix"
10071: profile3.Relations2d.AddFix(line4)
10072: stepName = "profile3.Relations2d.AddFix"
10073: profile3.Relations2d.AddFix(line6)
10074: stepName = "profile3.Dimensions.Constraint"
10075: profile3.Dimensions.Constraint = False
10076: stepName = "profile3.Dimensions.AddLength"
10077: dimension8 = profile3.Dimensions.AddLength(line4)
10078: stepName = "profile3.Dimensions.AddLength"
10079: dimension9 = profile3.Dimensions.AddLength(line5)
10080: stepName = "profile3.End"
10081: validation10 = profile3.[End](12)
10082: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10083: stepName = "profile3.Visible"
10084: profile3.Visible = False
10085: stepName = "helpers.BodyVolume"
10086: volume11 = BodyVolume(doc)
10087: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10088: array174 = TypedArray("Profile", New Object() {profile3})
10089: model = doc.Models.AddFiniteExtrudedProtrusion(1, array174, PlaneSide(plane1, 2, 2), 0.005)
10090: stepName = "helpers.CheckFeature"
10091: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10092: stepName = "model.ExtrudedProtrusions.Item"
10093: feature12 = model.ExtrudedProtrusions.Item(1)
10094: stepName = "helpers.FaceAt"
10095: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
10096: stepName = "doc.RefPlanes.AddParallelByDistance"
10097: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
10098: stepName = "doc.ProfileSets.Add"
10099: ps15 = doc.ProfileSets.Add()
10100: stepName = "ps15.Profiles.Add"
10101: profile16 = ps15.Profiles.Add(plane14)
10102: stepName = "profile16.Holes2d.Add"
10103: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
10104: stepName = "profile16.End"
10105: validation18 = profile16.[End](1)
10106: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
10107: stepName = "profile16.Visible"
10108: profile16.Visible = False
10109: stepName = "doc.HoleDataCollection.Add"
10110: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
10111: stepName = "helpers.BodyVolume"
10112: volume21 = BodyVolume(doc)
10113: stepName = "model.Holes.AddThroughAll"
10114: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
10115: stepName = "helpers.CheckFeature"
10116: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
10117: stepName = "helpers.BasePlane"
10118: plane22 = BasePlane(doc, "XY")
10119: stepName = "helpers.BodyVolume"
10120: volume24 = BodyVolume(doc)
10121: stepName = "model.Patterns.AddByRectangular"
10122: array175 = TypedArray("Hole", New Object() {hole20})
10123: pattern23 = model.Patterns.AddByRectangular(1, array175, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 2)
10124: stepName = "helpers.CheckFeature"
10125: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
10126: stepName = "helpers.CheckHolePattern"
10127: CheckHolePattern(model, 0.004, 0.0, 0.02, -0.01, 0.0)
            Case "X13a"
10129: stepName = "helpers.BasePlane"
10130: plane1 = BasePlane(doc, "XZ")
10131: stepName = "doc.ProfileSets.Add"
10132: ps2 = doc.ProfileSets.Add()
10133: stepName = "ps2.Profiles.Add"
10134: profile3 = ps2.Profiles.Add(plane1)
10135: stepName = "profile3.Lines2d.AddBy2Points"
10136: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
10137: stepName = "profile3.Lines2d.AddBy2Points"
10138: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
10139: stepName = "profile3.Lines2d.AddBy2Points"
10140: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
10141: stepName = "profile3.Lines2d.AddBy2Points"
10142: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
10143: stepName = "profile3.Relations2d.AddKeypoint"
10144: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10145: stepName = "profile3.Relations2d.AddKeypoint"
10146: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10147: stepName = "profile3.Relations2d.AddKeypoint"
10148: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10149: stepName = "profile3.Relations2d.AddKeypoint"
10150: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10151: stepName = "profile3.Relations2d.AddFix"
10152: profile3.Relations2d.AddFix(line4)
10153: stepName = "profile3.Relations2d.AddFix"
10154: profile3.Relations2d.AddFix(line6)
10155: stepName = "profile3.Dimensions.Constraint"
10156: profile3.Dimensions.Constraint = False
10157: stepName = "profile3.Dimensions.AddLength"
10158: dimension8 = profile3.Dimensions.AddLength(line4)
10159: stepName = "profile3.Dimensions.AddLength"
10160: dimension9 = profile3.Dimensions.AddLength(line5)
10161: stepName = "profile3.End"
10162: validation10 = profile3.[End](12)
10163: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10164: stepName = "profile3.Visible"
10165: profile3.Visible = False
10166: stepName = "profile3.Lines2d.AddBy2Points"
10167: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
10168: stepName = "profile3.SetAxisOfRevolution"
10169: axis12 = profile3.SetAxisOfRevolution(axisline11)
10170: stepName = "helpers.BodyVolume"
10171: volume13 = BodyVolume(doc)
10172: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
10173: array176 = TypedArray("Profile", New Object() {profile3})
10174: model = doc.Models.AddFiniteRevolvedProtrusion(1, array176, axis12, 2, 4.71238898038469)
10175: stepName = "helpers.CheckFeature"
10176: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
10177: stepName = "model.RevolvedProtrusions.Item"
10178: feature14 = model.RevolvedProtrusions.Item(1)
            Case "X13b"
10180: stepName = "helpers.BasePlane"
10181: plane1 = BasePlane(doc, "XZ")
10182: stepName = "doc.ProfileSets.Add"
10183: ps2 = doc.ProfileSets.Add()
10184: stepName = "ps2.Profiles.Add"
10185: profile3 = ps2.Profiles.Add(plane1)
10186: stepName = "profile3.Lines2d.AddBy2Points"
10187: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
10188: stepName = "profile3.Lines2d.AddBy2Points"
10189: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
10190: stepName = "profile3.Lines2d.AddBy2Points"
10191: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
10192: stepName = "profile3.Lines2d.AddBy2Points"
10193: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
10194: stepName = "profile3.Relations2d.AddKeypoint"
10195: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10196: stepName = "profile3.Relations2d.AddKeypoint"
10197: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10198: stepName = "profile3.Relations2d.AddKeypoint"
10199: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10200: stepName = "profile3.Relations2d.AddKeypoint"
10201: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10202: stepName = "profile3.Relations2d.AddFix"
10203: profile3.Relations2d.AddFix(line4)
10204: stepName = "profile3.Relations2d.AddFix"
10205: profile3.Relations2d.AddFix(line6)
10206: stepName = "profile3.Dimensions.Constraint"
10207: profile3.Dimensions.Constraint = False
10208: stepName = "profile3.Dimensions.AddLength"
10209: dimension8 = profile3.Dimensions.AddLength(line4)
10210: stepName = "profile3.Dimensions.AddLength"
10211: dimension9 = profile3.Dimensions.AddLength(line5)
10212: stepName = "profile3.End"
10213: validation10 = profile3.[End](12)
10214: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10215: stepName = "profile3.Visible"
10216: profile3.Visible = False
10217: stepName = "profile3.Lines2d.AddBy2Points"
10218: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
10219: stepName = "profile3.SetAxisOfRevolution"
10220: axis12 = profile3.SetAxisOfRevolution(axisline11)
10221: stepName = "helpers.BodyVolume"
10222: volume13 = BodyVolume(doc)
10223: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
10224: array177 = TypedArray("Profile", New Object() {profile3})
10225: model = doc.Models.AddFiniteRevolvedProtrusion(1, array177, axis12, 1, 4.71238898038469)
10226: stepName = "helpers.CheckFeature"
10227: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
10228: stepName = "model.RevolvedProtrusions.Item"
10229: feature14 = model.RevolvedProtrusions.Item(1)
            Case "X14a"
10231: stepName = "helpers.BasePlane"
10232: plane1 = BasePlane(doc, "XY")
10233: stepName = "doc.ProfileSets.Add"
10234: ps2 = doc.ProfileSets.Add()
10235: stepName = "ps2.Profiles.Add"
10236: profile3 = ps2.Profiles.Add(plane1)
10237: stepName = "profile3.Lines2d.AddBy2Points"
10238: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
10239: stepName = "profile3.Lines2d.AddBy2Points"
10240: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
10241: stepName = "profile3.Lines2d.AddBy2Points"
10242: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
10243: stepName = "profile3.Lines2d.AddBy2Points"
10244: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
10245: stepName = "profile3.Relations2d.AddKeypoint"
10246: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10247: stepName = "profile3.Relations2d.AddKeypoint"
10248: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10249: stepName = "profile3.Relations2d.AddKeypoint"
10250: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10251: stepName = "profile3.Relations2d.AddKeypoint"
10252: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10253: stepName = "profile3.Relations2d.AddFix"
10254: profile3.Relations2d.AddFix(line4)
10255: stepName = "profile3.Relations2d.AddFix"
10256: profile3.Relations2d.AddFix(line6)
10257: stepName = "profile3.Dimensions.Constraint"
10258: profile3.Dimensions.Constraint = False
10259: stepName = "profile3.Dimensions.AddLength"
10260: dimension8 = profile3.Dimensions.AddLength(line4)
10261: stepName = "profile3.Dimensions.AddLength"
10262: dimension9 = profile3.Dimensions.AddLength(line5)
10263: stepName = "profile3.End"
10264: validation10 = profile3.[End](12)
10265: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10266: stepName = "profile3.Visible"
10267: profile3.Visible = False
10268: stepName = "helpers.BodyVolume"
10269: volume11 = BodyVolume(doc)
10270: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10271: array178 = TypedArray("Profile", New Object() {profile3})
10272: model = doc.Models.AddFiniteExtrudedProtrusion(1, array178, PlaneSide(plane1, 2, 2), 0.01)
10273: stepName = "helpers.CheckFeature"
10274: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10275: stepName = "model.ExtrudedProtrusions.Item"
10276: feature12 = model.ExtrudedProtrusions.Item(1)
10277: stepName = "helpers.FaceAt"
10278: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
10279: stepName = "doc.RefPlanes.AddParallelByDistance"
10280: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
10281: stepName = "doc.ProfileSets.Add"
10282: ps15 = doc.ProfileSets.Add()
10283: stepName = "ps15.Profiles.Add"
10284: profile16 = ps15.Profiles.Add(plane14)
10285: stepName = "profile16.Lines2d.AddBy2Points"
10286: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
10287: stepName = "profile16.Lines2d.AddBy2Points"
10288: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
10289: stepName = "profile16.Lines2d.AddBy2Points"
10290: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
10291: stepName = "profile16.Lines2d.AddBy2Points"
10292: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
10293: stepName = "profile16.Relations2d.AddKeypoint"
10294: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
10295: stepName = "profile16.Relations2d.AddKeypoint"
10296: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
10297: stepName = "profile16.Relations2d.AddKeypoint"
10298: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
10299: stepName = "profile16.Relations2d.AddKeypoint"
10300: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
10301: stepName = "profile16.Relations2d.AddFix"
10302: profile16.Relations2d.AddFix(line17)
10303: stepName = "profile16.Relations2d.AddFix"
10304: profile16.Relations2d.AddFix(line19)
10305: stepName = "profile16.Dimensions.Constraint"
10306: profile16.Dimensions.Constraint = False
10307: stepName = "profile16.Dimensions.AddLength"
10308: dimension21 = profile16.Dimensions.AddLength(line17)
10309: stepName = "profile16.Dimensions.AddLength"
10310: dimension22 = profile16.Dimensions.AddLength(line18)
10311: stepName = "profile16.End"
10312: validation23 = profile16.[End](1)
10313: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
10314: stepName = "profile16.Visible"
10315: profile16.Visible = False
10316: stepName = "helpers.BodyVolume"
10317: volume25 = BodyVolume(doc)
10318: stepName = "model.ExtrudedProtrusions.AddFinite"
10319: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
10320: stepName = "helpers.CheckFeature"
10321: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
10322: stepName = "helpers.EdgeAt"
10323: edge26 = EdgeAt(model, -0.0025, 0.0175, 0.0025, 1)
10324: stepName = "helpers.EdgeAt"
10325: edge27 = EdgeAt(model, -0.0025, 0.0175, 0.0075, 1)
10326: stepName = "helpers.EdgeAt"
10327: edge28 = EdgeAt(model, 0.0025, 0.0175, 0.0025, 1)
10328: stepName = "helpers.EdgeAt"
10329: edge29 = EdgeAt(model, 0.0025, 0.0175, 0.0075, 1)
10330: stepName = "helpers.BodyVolume"
10331: volume31 = BodyVolume(doc)
10332: stepName = "model.Rounds.Add"
10333: array179 = TypedArray("Edge", New Object() {edge26, edge27, edge28, edge29})
10334: array180 = TypedArray("Double", New Object() {0.001, 0.001, 0.001, 0.001})
10335: round30 = model.Rounds.Add(4, array179, array180)
10336: stepName = "helpers.CheckFeature"
10337: CheckFeature(doc, round30, volume31, "change", "model.Rounds.Add", False)
10338: stepName = "helpers.BasePlane"
10339: plane32 = BasePlane(doc, "XZ")
10340: stepName = "helpers.BodyVolume"
10341: volume34 = BodyVolume(doc)
10342: stepName = "model.MirrorCopies.Add"
10343: array181 = TypedArray("Object", New Object() {feature24, round30})
10344: mirror33 = model.MirrorCopies.Add(plane32, 2, array181)
10345: stepName = "helpers.CheckFeature"
10346: CheckFeature(doc, mirror33, volume34, "change", "model.MirrorCopies.Add", False)
            Case "X14b"
10348: stepName = "helpers.BasePlane"
10349: plane1 = BasePlane(doc, "XY")
10350: stepName = "doc.ProfileSets.Add"
10351: ps2 = doc.ProfileSets.Add()
10352: stepName = "ps2.Profiles.Add"
10353: profile3 = ps2.Profiles.Add(plane1)
10354: stepName = "profile3.Lines2d.AddBy2Points"
10355: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
10356: stepName = "profile3.Lines2d.AddBy2Points"
10357: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
10358: stepName = "profile3.Lines2d.AddBy2Points"
10359: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
10360: stepName = "profile3.Lines2d.AddBy2Points"
10361: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
10362: stepName = "profile3.Relations2d.AddKeypoint"
10363: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10364: stepName = "profile3.Relations2d.AddKeypoint"
10365: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10366: stepName = "profile3.Relations2d.AddKeypoint"
10367: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10368: stepName = "profile3.Relations2d.AddKeypoint"
10369: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10370: stepName = "profile3.Relations2d.AddFix"
10371: profile3.Relations2d.AddFix(line4)
10372: stepName = "profile3.Relations2d.AddFix"
10373: profile3.Relations2d.AddFix(line6)
10374: stepName = "profile3.Dimensions.Constraint"
10375: profile3.Dimensions.Constraint = False
10376: stepName = "profile3.Dimensions.AddLength"
10377: dimension8 = profile3.Dimensions.AddLength(line4)
10378: stepName = "profile3.Dimensions.AddLength"
10379: dimension9 = profile3.Dimensions.AddLength(line5)
10380: stepName = "profile3.End"
10381: validation10 = profile3.[End](12)
10382: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10383: stepName = "profile3.Visible"
10384: profile3.Visible = False
10385: stepName = "helpers.BodyVolume"
10386: volume11 = BodyVolume(doc)
10387: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10388: array182 = TypedArray("Profile", New Object() {profile3})
10389: model = doc.Models.AddFiniteExtrudedProtrusion(1, array182, PlaneSide(plane1, 2, 2), 0.01)
10390: stepName = "helpers.CheckFeature"
10391: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10392: stepName = "model.ExtrudedProtrusions.Item"
10393: feature12 = model.ExtrudedProtrusions.Item(1)
10394: stepName = "helpers.FaceAt"
10395: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
10396: stepName = "doc.RefPlanes.AddParallelByDistance"
10397: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
10398: stepName = "doc.ProfileSets.Add"
10399: ps15 = doc.ProfileSets.Add()
10400: stepName = "ps15.Profiles.Add"
10401: profile16 = ps15.Profiles.Add(plane14)
10402: stepName = "profile16.Lines2d.AddBy2Points"
10403: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
10404: stepName = "profile16.Lines2d.AddBy2Points"
10405: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
10406: stepName = "profile16.Lines2d.AddBy2Points"
10407: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
10408: stepName = "profile16.Lines2d.AddBy2Points"
10409: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
10410: stepName = "profile16.Relations2d.AddKeypoint"
10411: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
10412: stepName = "profile16.Relations2d.AddKeypoint"
10413: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
10414: stepName = "profile16.Relations2d.AddKeypoint"
10415: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
10416: stepName = "profile16.Relations2d.AddKeypoint"
10417: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
10418: stepName = "profile16.Relations2d.AddFix"
10419: profile16.Relations2d.AddFix(line17)
10420: stepName = "profile16.Relations2d.AddFix"
10421: profile16.Relations2d.AddFix(line19)
10422: stepName = "profile16.Dimensions.Constraint"
10423: profile16.Dimensions.Constraint = False
10424: stepName = "profile16.Dimensions.AddLength"
10425: dimension21 = profile16.Dimensions.AddLength(line17)
10426: stepName = "profile16.Dimensions.AddLength"
10427: dimension22 = profile16.Dimensions.AddLength(line18)
10428: stepName = "profile16.End"
10429: validation23 = profile16.[End](1)
10430: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
10431: stepName = "profile16.Visible"
10432: profile16.Visible = False
10433: stepName = "helpers.BodyVolume"
10434: volume25 = BodyVolume(doc)
10435: stepName = "model.ExtrudedProtrusions.AddFinite"
10436: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
10437: stepName = "helpers.CheckFeature"
10438: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
10439: stepName = "helpers.EdgeAt"
10440: edge26 = EdgeAt(model, -0.0025, 0.0175, 0.0025, 1)
10441: stepName = "helpers.EdgeAt"
10442: edge27 = EdgeAt(model, -0.0025, 0.0175, 0.0075, 1)
10443: stepName = "helpers.EdgeAt"
10444: edge28 = EdgeAt(model, 0.0025, 0.0175, 0.0025, 1)
10445: stepName = "helpers.EdgeAt"
10446: edge29 = EdgeAt(model, 0.0025, 0.0175, 0.0075, 1)
10447: stepName = "helpers.BodyVolume"
10448: volume31 = BodyVolume(doc)
10449: stepName = "model.Rounds.Add"
10450: array183 = TypedArray("Edge", New Object() {edge26, edge27, edge28, edge29})
10451: array184 = TypedArray("Double", New Object() {0.001, 0.001, 0.001, 0.001})
10452: round30 = model.Rounds.Add(4, array183, array184)
10453: stepName = "helpers.CheckFeature"
10454: CheckFeature(doc, round30, volume31, "change", "model.Rounds.Add", False)
10455: stepName = "helpers.BasePlane"
10456: plane32 = BasePlane(doc, "XZ")
10457: stepName = "helpers.BodyVolume"
10458: volume34 = BodyVolume(doc)
10459: stepName = "model.MirrorCopies.Add"
10460: array185 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
10461: mirror33 = model.MirrorCopies.Add(plane32, 1, array185)
10462: stepName = "helpers.CheckFeature"
10463: CheckFeature(doc, mirror33, volume34, "add", "model.MirrorCopies.Add", False)
            Case "X15a"
10465: stepName = "helpers.BasePlane"
10466: plane1 = BasePlane(doc, "XY")
10467: stepName = "doc.ProfileSets.Add"
10468: ps2 = doc.ProfileSets.Add()
10469: stepName = "ps2.Profiles.Add"
10470: profile3 = ps2.Profiles.Add(plane1)
10471: stepName = "profile3.Lines2d.AddBy2Points"
10472: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
10473: stepName = "profile3.Lines2d.AddBy2Points"
10474: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
10475: stepName = "profile3.Lines2d.AddBy2Points"
10476: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
10477: stepName = "profile3.Lines2d.AddBy2Points"
10478: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
10479: stepName = "profile3.Relations2d.AddKeypoint"
10480: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10481: stepName = "profile3.Relations2d.AddKeypoint"
10482: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10483: stepName = "profile3.Relations2d.AddKeypoint"
10484: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10485: stepName = "profile3.Relations2d.AddKeypoint"
10486: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10487: stepName = "profile3.Relations2d.AddFix"
10488: profile3.Relations2d.AddFix(line4)
10489: stepName = "profile3.Relations2d.AddFix"
10490: profile3.Relations2d.AddFix(line6)
10491: stepName = "profile3.Dimensions.Constraint"
10492: profile3.Dimensions.Constraint = False
10493: stepName = "profile3.Dimensions.AddLength"
10494: dimension8 = profile3.Dimensions.AddLength(line4)
10495: stepName = "profile3.Dimensions.AddLength"
10496: dimension9 = profile3.Dimensions.AddLength(line5)
10497: stepName = "profile3.End"
10498: validation10 = profile3.[End](12)
10499: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10500: stepName = "profile3.Visible"
10501: profile3.Visible = False
10502: stepName = "helpers.BodyVolume"
10503: volume11 = BodyVolume(doc)
10504: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10505: array186 = TypedArray("Profile", New Object() {profile3})
10506: model = doc.Models.AddFiniteExtrudedProtrusion(1, array186, PlaneSide(plane1, 2, 2), 0.01)
10507: stepName = "helpers.CheckFeature"
10508: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10509: stepName = "model.ExtrudedProtrusions.Item"
10510: feature12 = model.ExtrudedProtrusions.Item(1)
10511: stepName = "helpers.EdgeAt"
10512: edge13 = EdgeAt(model, 0.01, 0.0, 0.01, 1)
10513: stepName = "helpers.BodyVolume"
10514: volume15 = BodyVolume(doc)
10515: stepName = "model.Chamfers.AddEqualSetback"
10516: array187 = TypedArray("Edge", New Object() {edge13})
10517: chamfer14 = model.Chamfers.AddEqualSetback(1, array187, 0.001)
10518: stepName = "helpers.CheckFeature"
10519: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
10520: stepName = "helpers.EdgeAt"
10521: edge16 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
10522: stepName = "helpers.BodyVolume"
10523: volume18 = BodyVolume(doc)
10524: stepName = "model.Rounds.Add"
10525: array188 = TypedArray("Edge", New Object() {edge16})
10526: array189 = TypedArray("Double", New Object() {0.002})
10527: round17 = model.Rounds.Add(1, array188, array189)
10528: stepName = "helpers.CheckFeature"
10529: CheckFeature(doc, round17, volume18, "change", "model.Rounds.Add", False)
            Case "X15b"
10531: stepName = "helpers.BasePlane"
10532: plane1 = BasePlane(doc, "XY")
10533: stepName = "doc.ProfileSets.Add"
10534: ps2 = doc.ProfileSets.Add()
10535: stepName = "ps2.Profiles.Add"
10536: profile3 = ps2.Profiles.Add(plane1)
10537: stepName = "profile3.Lines2d.AddBy2Points"
10538: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
10539: stepName = "profile3.Lines2d.AddBy2Points"
10540: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
10541: stepName = "profile3.Lines2d.AddBy2Points"
10542: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
10543: stepName = "profile3.Lines2d.AddBy2Points"
10544: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
10545: stepName = "profile3.Relations2d.AddKeypoint"
10546: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10547: stepName = "profile3.Relations2d.AddKeypoint"
10548: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10549: stepName = "profile3.Relations2d.AddKeypoint"
10550: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10551: stepName = "profile3.Relations2d.AddKeypoint"
10552: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10553: stepName = "profile3.Relations2d.AddFix"
10554: profile3.Relations2d.AddFix(line4)
10555: stepName = "profile3.Relations2d.AddFix"
10556: profile3.Relations2d.AddFix(line6)
10557: stepName = "profile3.Dimensions.Constraint"
10558: profile3.Dimensions.Constraint = False
10559: stepName = "profile3.Dimensions.AddLength"
10560: dimension8 = profile3.Dimensions.AddLength(line4)
10561: stepName = "profile3.Dimensions.AddLength"
10562: dimension9 = profile3.Dimensions.AddLength(line5)
10563: stepName = "profile3.End"
10564: validation10 = profile3.[End](12)
10565: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10566: stepName = "profile3.Visible"
10567: profile3.Visible = False
10568: stepName = "helpers.BodyVolume"
10569: volume11 = BodyVolume(doc)
10570: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10571: array190 = TypedArray("Profile", New Object() {profile3})
10572: model = doc.Models.AddFiniteExtrudedProtrusion(1, array190, PlaneSide(plane1, 2, 2), 0.01)
10573: stepName = "helpers.CheckFeature"
10574: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10575: stepName = "model.ExtrudedProtrusions.Item"
10576: feature12 = model.ExtrudedProtrusions.Item(1)
10577: stepName = "helpers.EdgeAt"
10578: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
10579: stepName = "helpers.BodyVolume"
10580: volume15 = BodyVolume(doc)
10581: stepName = "model.Rounds.Add"
10582: array191 = TypedArray("Edge", New Object() {edge13})
10583: array192 = TypedArray("Double", New Object() {0.002})
10584: round14 = model.Rounds.Add(1, array191, array192)
10585: stepName = "helpers.CheckFeature"
10586: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "E01a"
10588: stepName = "helpers.BasePlane"
10589: plane1 = BasePlane(doc, "XY")
10590: stepName = "doc.RefPlanes.AddParallelByDistance"
10591: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
10592: stepName = "helpers.BasePlane"
10593: plane3 = BasePlane(doc, "XY")
10594: stepName = "doc.RefPlanes.AddParallelByDistance"
10595: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
10596: stepName = "helpers.BasePlane"
10597: plane5 = BasePlane(doc, "XY")
10598: stepName = "doc.ProfileSets.Add"
10599: ps6 = doc.ProfileSets.Add()
10600: stepName = "ps6.Profiles.Add"
10601: profile7 = ps6.Profiles.Add(plane5)
10602: stepName = "profile7.Lines2d.AddBy2Points"
10603: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
10604: stepName = "profile7.Lines2d.AddBy2Points"
10605: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
10606: stepName = "profile7.Lines2d.AddBy2Points"
10607: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
10608: stepName = "profile7.Lines2d.AddBy2Points"
10609: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
10610: stepName = "profile7.Relations2d.AddKeypoint"
10611: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
10612: stepName = "profile7.Relations2d.AddKeypoint"
10613: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
10614: stepName = "profile7.Relations2d.AddKeypoint"
10615: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
10616: stepName = "profile7.Relations2d.AddKeypoint"
10617: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
10618: stepName = "profile7.Relations2d.AddFix"
10619: profile7.Relations2d.AddFix(line8)
10620: stepName = "profile7.Relations2d.AddFix"
10621: profile7.Relations2d.AddFix(line10)
10622: stepName = "profile7.Dimensions.Constraint"
10623: profile7.Dimensions.Constraint = False
10624: stepName = "profile7.Dimensions.AddLength"
10625: dimension12 = profile7.Dimensions.AddLength(line8)
10626: stepName = "profile7.Dimensions.AddLength"
10627: dimension13 = profile7.Dimensions.AddLength(line9)
10628: stepName = "profile7.End"
10629: validation14 = profile7.[End](12)
10630: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
10631: stepName = "profile7.Visible"
10632: profile7.Visible = False
10633: stepName = "helpers.BodyVolume"
10634: volume15 = BodyVolume(doc)
10635: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10636: array193 = TypedArray("Profile", New Object() {profile7})
10637: model = doc.Models.AddFiniteExtrudedProtrusion(1, array193, PlaneSide(plane5, 2, 2), 0.01)
10638: stepName = "helpers.CheckFeature"
10639: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10640: stepName = "model.ExtrudedProtrusions.Item"
10641: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01b"
10643: stepName = "helpers.BasePlane"
10644: plane1 = BasePlane(doc, "XY")
10645: stepName = "doc.RefPlanes.AddParallelByDistance"
10646: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
10647: stepName = "helpers.BasePlane"
10648: plane3 = BasePlane(doc, "XY")
10649: stepName = "doc.RefPlanes.AddParallelByDistance"
10650: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
10651: stepName = "helpers.BasePlane"
10652: plane5 = BasePlane(doc, "XY")
10653: stepName = "doc.ProfileSets.Add"
10654: ps6 = doc.ProfileSets.Add()
10655: stepName = "ps6.Profiles.Add"
10656: profile7 = ps6.Profiles.Add(plane5)
10657: stepName = "profile7.Lines2d.AddBy2Points"
10658: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
10659: stepName = "profile7.Lines2d.AddBy2Points"
10660: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
10661: stepName = "profile7.Lines2d.AddBy2Points"
10662: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
10663: stepName = "profile7.Lines2d.AddBy2Points"
10664: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
10665: stepName = "profile7.Relations2d.AddKeypoint"
10666: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
10667: stepName = "profile7.Relations2d.AddKeypoint"
10668: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
10669: stepName = "profile7.Relations2d.AddKeypoint"
10670: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
10671: stepName = "profile7.Relations2d.AddKeypoint"
10672: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
10673: stepName = "profile7.Relations2d.AddFix"
10674: profile7.Relations2d.AddFix(line8)
10675: stepName = "profile7.Relations2d.AddFix"
10676: profile7.Relations2d.AddFix(line10)
10677: stepName = "profile7.Dimensions.Constraint"
10678: profile7.Dimensions.Constraint = False
10679: stepName = "profile7.Dimensions.AddLength"
10680: dimension12 = profile7.Dimensions.AddLength(line8)
10681: stepName = "profile7.Dimensions.AddLength"
10682: dimension13 = profile7.Dimensions.AddLength(line9)
10683: stepName = "profile7.End"
10684: validation14 = profile7.[End](12)
10685: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
10686: stepName = "profile7.Visible"
10687: profile7.Visible = False
10688: stepName = "helpers.BodyVolume"
10689: volume15 = BodyVolume(doc)
10690: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10691: array194 = TypedArray("Profile", New Object() {profile7})
10692: model = doc.Models.AddFiniteExtrudedProtrusion(1, array194, PlaneSide(plane5, 2, 3), 0.01)
10693: stepName = "helpers.CheckFeature"
10694: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10695: stepName = "model.ExtrudedProtrusions.Item"
10696: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01c"
10698: stepName = "helpers.BasePlane"
10699: plane1 = BasePlane(doc, "XY")
10700: stepName = "doc.RefPlanes.AddParallelByDistance"
10701: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
10702: stepName = "helpers.BasePlane"
10703: plane3 = BasePlane(doc, "XY")
10704: stepName = "doc.RefPlanes.AddParallelByDistance"
10705: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
10706: stepName = "helpers.BasePlane"
10707: plane5 = BasePlane(doc, "XY")
10708: stepName = "doc.ProfileSets.Add"
10709: ps6 = doc.ProfileSets.Add()
10710: stepName = "ps6.Profiles.Add"
10711: profile7 = ps6.Profiles.Add(plane5)
10712: stepName = "profile7.Lines2d.AddBy2Points"
10713: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
10714: stepName = "profile7.Lines2d.AddBy2Points"
10715: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
10716: stepName = "profile7.Lines2d.AddBy2Points"
10717: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
10718: stepName = "profile7.Lines2d.AddBy2Points"
10719: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
10720: stepName = "profile7.Relations2d.AddKeypoint"
10721: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
10722: stepName = "profile7.Relations2d.AddKeypoint"
10723: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
10724: stepName = "profile7.Relations2d.AddKeypoint"
10725: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
10726: stepName = "profile7.Relations2d.AddKeypoint"
10727: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
10728: stepName = "profile7.Relations2d.AddFix"
10729: profile7.Relations2d.AddFix(line8)
10730: stepName = "profile7.Relations2d.AddFix"
10731: profile7.Relations2d.AddFix(line10)
10732: stepName = "profile7.Dimensions.Constraint"
10733: profile7.Dimensions.Constraint = False
10734: stepName = "profile7.Dimensions.AddLength"
10735: dimension12 = profile7.Dimensions.AddLength(line8)
10736: stepName = "profile7.Dimensions.AddLength"
10737: dimension13 = profile7.Dimensions.AddLength(line9)
10738: stepName = "profile7.End"
10739: validation14 = profile7.[End](12)
10740: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
10741: stepName = "profile7.Visible"
10742: profile7.Visible = False
10743: stepName = "helpers.BodyVolume"
10744: volume15 = BodyVolume(doc)
10745: stepName = "helpers.ExtrudeTwoSided"
10746: model = ExtrudeTwoSided(doc, profile7, 0.01, 0.004)
10747: stepName = "helpers.CheckFeature"
10748: CheckFeature(doc, model, volume15, "add", "two-sided extrusion", True)
10749: stepName = "model.ExtrudedProtrusions.Item"
10750: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01d"
10752: stepName = "helpers.BasePlane"
10753: plane1 = BasePlane(doc, "XY")
10754: stepName = "doc.RefPlanes.AddParallelByDistance"
10755: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
10756: stepName = "helpers.BasePlane"
10757: plane3 = BasePlane(doc, "XY")
10758: stepName = "doc.RefPlanes.AddParallelByDistance"
10759: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
10760: stepName = "helpers.BasePlane"
10761: plane5 = BasePlane(doc, "XY")
10762: stepName = "doc.ProfileSets.Add"
10763: ps6 = doc.ProfileSets.Add()
10764: stepName = "ps6.Profiles.Add"
10765: profile7 = ps6.Profiles.Add(plane5)
10766: stepName = "profile7.Lines2d.AddBy2Points"
10767: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
10768: stepName = "profile7.Lines2d.AddBy2Points"
10769: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
10770: stepName = "profile7.Lines2d.AddBy2Points"
10771: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
10772: stepName = "profile7.Lines2d.AddBy2Points"
10773: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
10774: stepName = "profile7.Relations2d.AddKeypoint"
10775: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
10776: stepName = "profile7.Relations2d.AddKeypoint"
10777: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
10778: stepName = "profile7.Relations2d.AddKeypoint"
10779: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
10780: stepName = "profile7.Relations2d.AddKeypoint"
10781: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
10782: stepName = "profile7.Relations2d.AddFix"
10783: profile7.Relations2d.AddFix(line8)
10784: stepName = "profile7.Relations2d.AddFix"
10785: profile7.Relations2d.AddFix(line10)
10786: stepName = "profile7.Dimensions.Constraint"
10787: profile7.Dimensions.Constraint = False
10788: stepName = "profile7.Dimensions.AddLength"
10789: dimension12 = profile7.Dimensions.AddLength(line8)
10790: stepName = "profile7.Dimensions.AddLength"
10791: dimension13 = profile7.Dimensions.AddLength(line9)
10792: stepName = "profile7.End"
10793: validation14 = profile7.[End](12)
10794: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
10795: stepName = "profile7.Visible"
10796: profile7.Visible = False
10797: stepName = "helpers.BasePlane"
10798: plane15 = BasePlane(doc, "XY")
10799: stepName = "doc.RefPlanes.AddParallelByDistance"
10800: plane16 = doc.RefPlanes.AddParallelByDistance(plane15, 0.012, PlaneSide(plane15, 2, 2))
10801: stepName = "helpers.BodyVolume"
10802: volume17 = BodyVolume(doc)
10803: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10804: array195 = TypedArray("Profile", New Object() {profile7})
10805: model = doc.Models.AddFiniteExtrudedProtrusion(1, array195, PlaneSide(plane5, 2, 2), 0.01, System.Reflection.Missing.Value, System.Reflection.Missing.Value, plane5, plane16)
10806: stepName = "helpers.CheckFeature"
10807: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10808: stepName = "model.ExtrudedProtrusions.Item"
10809: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "E01e"
10811: stepName = "helpers.BasePlane"
10812: plane1 = BasePlane(doc, "XY")
10813: stepName = "doc.RefPlanes.AddParallelByDistance"
10814: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
10815: stepName = "helpers.BasePlane"
10816: plane3 = BasePlane(doc, "XY")
10817: stepName = "doc.RefPlanes.AddParallelByDistance"
10818: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
10819: stepName = "helpers.BasePlane"
10820: plane5 = BasePlane(doc, "XY")
10821: stepName = "doc.ProfileSets.Add"
10822: ps6 = doc.ProfileSets.Add()
10823: stepName = "ps6.Profiles.Add"
10824: profile7 = ps6.Profiles.Add(plane5)
10825: stepName = "profile7.Lines2d.AddBy2Points"
10826: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
10827: stepName = "profile7.Lines2d.AddBy2Points"
10828: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
10829: stepName = "profile7.Lines2d.AddBy2Points"
10830: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
10831: stepName = "profile7.Lines2d.AddBy2Points"
10832: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
10833: stepName = "profile7.Relations2d.AddKeypoint"
10834: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
10835: stepName = "profile7.Relations2d.AddKeypoint"
10836: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
10837: stepName = "profile7.Relations2d.AddKeypoint"
10838: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
10839: stepName = "profile7.Relations2d.AddKeypoint"
10840: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
10841: stepName = "profile7.Relations2d.AddFix"
10842: profile7.Relations2d.AddFix(line8)
10843: stepName = "profile7.Relations2d.AddFix"
10844: profile7.Relations2d.AddFix(line10)
10845: stepName = "profile7.Dimensions.Constraint"
10846: profile7.Dimensions.Constraint = False
10847: stepName = "profile7.Dimensions.AddLength"
10848: dimension12 = profile7.Dimensions.AddLength(line8)
10849: stepName = "profile7.Dimensions.AddLength"
10850: dimension13 = profile7.Dimensions.AddLength(line9)
10851: stepName = "profile7.End"
10852: validation14 = profile7.[End](12)
10853: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
10854: stepName = "profile7.Visible"
10855: profile7.Visible = False
10856: stepName = "helpers.BasePlane"
10857: plane15 = BasePlane(doc, "XY")
10858: stepName = "doc.RefPlanes.AddParallelByDistance"
10859: plane16 = doc.RefPlanes.AddParallelByDistance(plane15, 0.012, PlaneSide(plane15, 2, 2))
10860: stepName = "helpers.BasePlane"
10861: plane17 = BasePlane(doc, "XY")
10862: stepName = "doc.RefPlanes.AddParallelByDistance"
10863: plane18 = doc.RefPlanes.AddParallelByDistance(plane17, 0.003, PlaneSide(plane17, 2, 1))
10864: stepName = "helpers.BodyVolume"
10865: volume19 = BodyVolume(doc)
10866: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10867: array196 = TypedArray("Profile", New Object() {profile7})
10868: model = doc.Models.AddFiniteExtrudedProtrusion(1, array196, PlaneSide(plane5, 2, 2), 0.01, System.Reflection.Missing.Value, System.Reflection.Missing.Value, plane18, plane16)
10869: stepName = "helpers.CheckFeature"
10870: CheckFeature(doc, model, volume19, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10871: stepName = "model.ExtrudedProtrusions.Item"
10872: feature20 = model.ExtrudedProtrusions.Item(1)
            Case "E01f"
10874: stepName = "helpers.BasePlane"
10875: plane1 = BasePlane(doc, "XY")
10876: stepName = "doc.RefPlanes.AddParallelByDistance"
10877: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
10878: stepName = "helpers.BasePlane"
10879: plane3 = BasePlane(doc, "XY")
10880: stepName = "doc.RefPlanes.AddParallelByDistance"
10881: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
10882: stepName = "helpers.BasePlane"
10883: plane5 = BasePlane(doc, "XY")
10884: stepName = "doc.ProfileSets.Add"
10885: ps6 = doc.ProfileSets.Add()
10886: stepName = "ps6.Profiles.Add"
10887: profile7 = ps6.Profiles.Add(plane5)
10888: stepName = "profile7.Lines2d.AddBy2Points"
10889: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
10890: stepName = "profile7.Lines2d.AddBy2Points"
10891: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
10892: stepName = "profile7.Lines2d.AddBy2Points"
10893: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
10894: stepName = "profile7.Lines2d.AddBy2Points"
10895: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
10896: stepName = "profile7.Relations2d.AddKeypoint"
10897: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
10898: stepName = "profile7.Relations2d.AddKeypoint"
10899: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
10900: stepName = "profile7.Relations2d.AddKeypoint"
10901: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
10902: stepName = "profile7.Relations2d.AddKeypoint"
10903: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
10904: stepName = "profile7.Relations2d.AddFix"
10905: profile7.Relations2d.AddFix(line8)
10906: stepName = "profile7.Relations2d.AddFix"
10907: profile7.Relations2d.AddFix(line10)
10908: stepName = "profile7.Dimensions.Constraint"
10909: profile7.Dimensions.Constraint = False
10910: stepName = "profile7.Dimensions.AddLength"
10911: dimension12 = profile7.Dimensions.AddLength(line8)
10912: stepName = "profile7.Dimensions.AddLength"
10913: dimension13 = profile7.Dimensions.AddLength(line9)
10914: stepName = "profile7.End"
10915: validation14 = profile7.[End](12)
10916: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
10917: stepName = "profile7.Visible"
10918: profile7.Visible = False
10919: stepName = "helpers.BodyVolume"
10920: volume15 = BodyVolume(doc)
10921: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10922: array197 = TypedArray("Profile", New Object() {profile7})
10923: model = doc.Models.AddFiniteExtrudedProtrusion(1, array197, PlaneSide(plane5, 2, 2), 0.01)
10924: stepName = "helpers.CheckFeature"
10925: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10926: stepName = "model.ExtrudedProtrusions.Item"
10927: feature16 = model.ExtrudedProtrusions.Item(1)
10928: stepName = "helpers.BodyVolume"
10929: volume17 = BodyVolume(doc)
10930: stepName = "helpers.TaperExtrusion"
10931: TaperExtrusion(doc, feature16, 0.08726646259971647, True)
10932: stepName = "helpers.CheckFeature"
10933: CheckFeature(doc, model, volume17, "change", "taper", True)
            Case "E02a"
10935: stepName = "helpers.BasePlane"
10936: plane1 = BasePlane(doc, "XY")
10937: stepName = "doc.ProfileSets.Add"
10938: ps2 = doc.ProfileSets.Add()
10939: stepName = "ps2.Profiles.Add"
10940: profile3 = ps2.Profiles.Add(plane1)
10941: stepName = "profile3.Lines2d.AddBy2Points"
10942: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
10943: stepName = "profile3.Lines2d.AddBy2Points"
10944: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
10945: stepName = "profile3.Lines2d.AddBy2Points"
10946: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
10947: stepName = "profile3.Lines2d.AddBy2Points"
10948: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
10949: stepName = "profile3.Relations2d.AddKeypoint"
10950: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10951: stepName = "profile3.Relations2d.AddKeypoint"
10952: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10953: stepName = "profile3.Relations2d.AddKeypoint"
10954: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10955: stepName = "profile3.Relations2d.AddKeypoint"
10956: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10957: stepName = "profile3.Relations2d.AddFix"
10958: profile3.Relations2d.AddFix(line4)
10959: stepName = "profile3.Relations2d.AddFix"
10960: profile3.Relations2d.AddFix(line6)
10961: stepName = "profile3.Dimensions.Constraint"
10962: profile3.Dimensions.Constraint = False
10963: stepName = "profile3.Dimensions.AddLength"
10964: dimension8 = profile3.Dimensions.AddLength(line4)
10965: stepName = "profile3.Dimensions.AddLength"
10966: dimension9 = profile3.Dimensions.AddLength(line5)
10967: stepName = "profile3.End"
10968: validation10 = profile3.[End](12)
10969: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10970: stepName = "profile3.Visible"
10971: profile3.Visible = False
10972: stepName = "helpers.BodyVolume"
10973: volume11 = BodyVolume(doc)
10974: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10975: array198 = TypedArray("Profile", New Object() {profile3})
10976: model = doc.Models.AddFiniteExtrudedProtrusion(1, array198, PlaneSide(plane1, 2, 2), 0.01)
10977: stepName = "helpers.CheckFeature"
10978: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10979: stepName = "model.ExtrudedProtrusions.Item"
10980: feature12 = model.ExtrudedProtrusions.Item(1)
10981: stepName = "helpers.BasePlane"
10982: plane13 = BasePlane(doc, "XY")
10983: stepName = "doc.ProfileSets.Add"
10984: ps14 = doc.ProfileSets.Add()
10985: stepName = "ps14.Profiles.Add"
10986: profile15 = ps14.Profiles.Add(plane13)
10987: stepName = "profile15.Circles2d.AddByCenterRadius"
10988: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
10989: stepName = "profile15.Relations2d.AddFix"
10990: profile15.Relations2d.AddFix(circle16)
10991: stepName = "profile15.Dimensions.Constraint"
10992: profile15.Dimensions.Constraint = False
10993: stepName = "profile15.Dimensions.AddCircularDiameter"
10994: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
10995: stepName = "profile15.End"
10996: validation18 = profile15.[End](12)
10997: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
10998: stepName = "profile15.Visible"
10999: profile15.Visible = False
11000: stepName = "helpers.NewBody"
11001: NewBody(doc, "Body3")
11002: stepName = "helpers.BodyVolume"
11003: volume19 = BodyVolume(doc)
11004: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11005: array199 = TypedArray("Profile", New Object() {profile15})
11006: model = doc.Models.AddFiniteExtrudedProtrusion(1, array199, PlaneSide(plane13, 2, 2), 0.015)
11007: stepName = "helpers.CheckFeature"
11008: CheckFeature(doc, model, volume19, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
            Case "E02b"
11010: stepName = "helpers.BasePlane"
11011: plane1 = BasePlane(doc, "XY")
11012: stepName = "doc.ProfileSets.Add"
11013: ps2 = doc.ProfileSets.Add()
11014: stepName = "ps2.Profiles.Add"
11015: profile3 = ps2.Profiles.Add(plane1)
11016: stepName = "profile3.Lines2d.AddBy2Points"
11017: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11018: stepName = "profile3.Lines2d.AddBy2Points"
11019: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11020: stepName = "profile3.Lines2d.AddBy2Points"
11021: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11022: stepName = "profile3.Lines2d.AddBy2Points"
11023: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11024: stepName = "profile3.Relations2d.AddKeypoint"
11025: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11026: stepName = "profile3.Relations2d.AddKeypoint"
11027: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11028: stepName = "profile3.Relations2d.AddKeypoint"
11029: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11030: stepName = "profile3.Relations2d.AddKeypoint"
11031: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11032: stepName = "profile3.Relations2d.AddFix"
11033: profile3.Relations2d.AddFix(line4)
11034: stepName = "profile3.Relations2d.AddFix"
11035: profile3.Relations2d.AddFix(line6)
11036: stepName = "profile3.Dimensions.Constraint"
11037: profile3.Dimensions.Constraint = False
11038: stepName = "profile3.Dimensions.AddLength"
11039: dimension8 = profile3.Dimensions.AddLength(line4)
11040: stepName = "profile3.Dimensions.AddLength"
11041: dimension9 = profile3.Dimensions.AddLength(line5)
11042: stepName = "profile3.End"
11043: validation10 = profile3.[End](12)
11044: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11045: stepName = "profile3.Visible"
11046: profile3.Visible = False
11047: stepName = "helpers.BodyVolume"
11048: volume11 = BodyVolume(doc)
11049: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11050: array200 = TypedArray("Profile", New Object() {profile3})
11051: model = doc.Models.AddFiniteExtrudedProtrusion(1, array200, PlaneSide(plane1, 2, 2), 0.01)
11052: stepName = "helpers.CheckFeature"
11053: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11054: stepName = "model.ExtrudedProtrusions.Item"
11055: feature12 = model.ExtrudedProtrusions.Item(1)
11056: stepName = "helpers.BasePlane"
11057: plane13 = BasePlane(doc, "XY")
11058: stepName = "doc.ProfileSets.Add"
11059: ps14 = doc.ProfileSets.Add()
11060: stepName = "ps14.Profiles.Add"
11061: profile15 = ps14.Profiles.Add(plane13)
11062: stepName = "profile15.Circles2d.AddByCenterRadius"
11063: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
11064: stepName = "profile15.Relations2d.AddFix"
11065: profile15.Relations2d.AddFix(circle16)
11066: stepName = "profile15.Dimensions.Constraint"
11067: profile15.Dimensions.Constraint = False
11068: stepName = "profile15.Dimensions.AddCircularDiameter"
11069: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
11070: stepName = "profile15.End"
11071: validation18 = profile15.[End](12)
11072: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
11073: stepName = "profile15.Visible"
11074: profile15.Visible = False
11075: stepName = "helpers.BodyVolume"
11076: volume20 = BodyVolume(doc)
11077: stepName = "model.ExtrudedProtrusions.AddFinite"
11078: feature19 = model.ExtrudedProtrusions.AddFinite(profile15, 1, PlaneSide(plane13, 2, 2), 0.015)
11079: stepName = "helpers.CheckFeature"
11080: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "E02c"
11082: stepName = "helpers.BasePlane"
11083: plane1 = BasePlane(doc, "XY")
11084: stepName = "doc.ProfileSets.Add"
11085: ps2 = doc.ProfileSets.Add()
11086: stepName = "ps2.Profiles.Add"
11087: profile3 = ps2.Profiles.Add(plane1)
11088: stepName = "profile3.Lines2d.AddBy2Points"
11089: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11090: stepName = "profile3.Lines2d.AddBy2Points"
11091: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11092: stepName = "profile3.Lines2d.AddBy2Points"
11093: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11094: stepName = "profile3.Lines2d.AddBy2Points"
11095: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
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
11114: stepName = "profile3.End"
11115: validation10 = profile3.[End](12)
11116: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11117: stepName = "profile3.Visible"
11118: profile3.Visible = False
11119: stepName = "helpers.BodyVolume"
11120: volume11 = BodyVolume(doc)
11121: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11122: array201 = TypedArray("Profile", New Object() {profile3})
11123: model = doc.Models.AddFiniteExtrudedProtrusion(1, array201, PlaneSide(plane1, 2, 2), 0.01)
11124: stepName = "helpers.CheckFeature"
11125: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11126: stepName = "model.ExtrudedProtrusions.Item"
11127: feature12 = model.ExtrudedProtrusions.Item(1)
11128: stepName = "helpers.BasePlane"
11129: plane13 = BasePlane(doc, "XY")
11130: stepName = "doc.ProfileSets.Add"
11131: ps14 = doc.ProfileSets.Add()
11132: stepName = "ps14.Profiles.Add"
11133: profile15 = ps14.Profiles.Add(plane13)
11134: stepName = "profile15.Circles2d.AddByCenterRadius"
11135: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
11136: stepName = "profile15.Relations2d.AddFix"
11137: profile15.Relations2d.AddFix(circle16)
11138: stepName = "profile15.Dimensions.Constraint"
11139: profile15.Dimensions.Constraint = False
11140: stepName = "profile15.Dimensions.AddCircularDiameter"
11141: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
11142: stepName = "profile15.End"
11143: validation18 = profile15.[End](12)
11144: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
11145: stepName = "profile15.Visible"
11146: profile15.Visible = False
11147: stepName = "helpers.BodyVolume"
11148: volume20 = BodyVolume(doc)
11149: stepName = "model.ExtrudedCutouts.AddFinite"
11150: feature19 = model.ExtrudedCutouts.AddFinite(profile15, 1, PlaneSide(plane13, 2, 2), 0.015)
11151: stepName = "helpers.CheckFeature"
11152: CheckFeature(doc, feature19, volume20, "change", "model.ExtrudedCutouts.AddFinite", False)
            Case "E02d"
11154: stepName = "helpers.BasePlane"
11155: plane1 = BasePlane(doc, "XY")
11156: stepName = "doc.ProfileSets.Add"
11157: ps2 = doc.ProfileSets.Add()
11158: stepName = "ps2.Profiles.Add"
11159: profile3 = ps2.Profiles.Add(plane1)
11160: stepName = "profile3.Lines2d.AddBy2Points"
11161: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11162: stepName = "profile3.Lines2d.AddBy2Points"
11163: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11164: stepName = "profile3.Lines2d.AddBy2Points"
11165: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11166: stepName = "profile3.Lines2d.AddBy2Points"
11167: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11168: stepName = "profile3.Relations2d.AddKeypoint"
11169: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11170: stepName = "profile3.Relations2d.AddKeypoint"
11171: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11172: stepName = "profile3.Relations2d.AddKeypoint"
11173: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11174: stepName = "profile3.Relations2d.AddKeypoint"
11175: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11176: stepName = "profile3.Relations2d.AddFix"
11177: profile3.Relations2d.AddFix(line4)
11178: stepName = "profile3.Relations2d.AddFix"
11179: profile3.Relations2d.AddFix(line6)
11180: stepName = "profile3.Dimensions.Constraint"
11181: profile3.Dimensions.Constraint = False
11182: stepName = "profile3.Dimensions.AddLength"
11183: dimension8 = profile3.Dimensions.AddLength(line4)
11184: stepName = "profile3.Dimensions.AddLength"
11185: dimension9 = profile3.Dimensions.AddLength(line5)
11186: stepName = "profile3.End"
11187: validation10 = profile3.[End](12)
11188: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11189: stepName = "profile3.Visible"
11190: profile3.Visible = False
11191: stepName = "helpers.BodyVolume"
11192: volume11 = BodyVolume(doc)
11193: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11194: array202 = TypedArray("Profile", New Object() {profile3})
11195: model = doc.Models.AddFiniteExtrudedProtrusion(1, array202, PlaneSide(plane1, 2, 2), 0.01)
11196: stepName = "helpers.CheckFeature"
11197: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11198: stepName = "model.ExtrudedProtrusions.Item"
11199: feature12 = model.ExtrudedProtrusions.Item(1)
11200: stepName = "helpers.BasePlane"
11201: plane13 = BasePlane(doc, "XY")
11202: stepName = "doc.ProfileSets.Add"
11203: ps14 = doc.ProfileSets.Add()
11204: stepName = "ps14.Profiles.Add"
11205: profile15 = ps14.Profiles.Add(plane13)
11206: stepName = "profile15.Circles2d.AddByCenterRadius"
11207: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
11208: stepName = "profile15.Relations2d.AddFix"
11209: profile15.Relations2d.AddFix(circle16)
11210: stepName = "profile15.Dimensions.Constraint"
11211: profile15.Dimensions.Constraint = False
11212: stepName = "profile15.Dimensions.AddCircularDiameter"
11213: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
11214: stepName = "profile15.End"
11215: validation18 = profile15.[End](12)
11216: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
11217: stepName = "profile15.Visible"
11218: profile15.Visible = False
11219: stepName = "helpers.NewBody"
11220: NewBody(doc, "Body3")
11221: stepName = "helpers.BodyVolume"
11222: volume19 = BodyVolume(doc)
11223: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11224: array203 = TypedArray("Profile", New Object() {profile15})
11225: model = doc.Models.AddFiniteExtrudedProtrusion(1, array203, PlaneSide(plane13, 2, 2), 0.015)
11226: stepName = "helpers.CheckFeature"
11227: CheckFeature(doc, model, volume19, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11228: stepName = "helpers.BodyVolume"
11229: volume20 = BodyVolume(doc)
11230: stepName = "helpers.IntersectBodies"
11231: IntersectBodies(doc, 1, 2)
11232: stepName = "helpers.CheckFeature"
11233: CheckFeature(doc, model, volume20, "change", "intersect", True)
            Case "E02e"
11235: stepName = "helpers.BasePlane"
11236: plane1 = BasePlane(doc, "XY")
11237: stepName = "doc.ProfileSets.Add"
11238: ps2 = doc.ProfileSets.Add()
11239: stepName = "ps2.Profiles.Add"
11240: profile3 = ps2.Profiles.Add(plane1)
11241: stepName = "profile3.Lines2d.AddBy2Points"
11242: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11243: stepName = "profile3.Lines2d.AddBy2Points"
11244: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11245: stepName = "profile3.Lines2d.AddBy2Points"
11246: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11247: stepName = "profile3.Lines2d.AddBy2Points"
11248: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11249: stepName = "profile3.Relations2d.AddKeypoint"
11250: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11251: stepName = "profile3.Relations2d.AddKeypoint"
11252: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11253: stepName = "profile3.Relations2d.AddKeypoint"
11254: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11255: stepName = "profile3.Relations2d.AddKeypoint"
11256: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11257: stepName = "profile3.Relations2d.AddFix"
11258: profile3.Relations2d.AddFix(line4)
11259: stepName = "profile3.Relations2d.AddFix"
11260: profile3.Relations2d.AddFix(line6)
11261: stepName = "profile3.Dimensions.Constraint"
11262: profile3.Dimensions.Constraint = False
11263: stepName = "profile3.Dimensions.AddLength"
11264: dimension8 = profile3.Dimensions.AddLength(line4)
11265: stepName = "profile3.Dimensions.AddLength"
11266: dimension9 = profile3.Dimensions.AddLength(line5)
11267: stepName = "profile3.End"
11268: validation10 = profile3.[End](12)
11269: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11270: stepName = "profile3.Visible"
11271: profile3.Visible = False
11272: stepName = "helpers.BodyVolume"
11273: volume11 = BodyVolume(doc)
11274: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11275: array204 = TypedArray("Profile", New Object() {profile3})
11276: model = doc.Models.AddFiniteExtrudedProtrusion(1, array204, PlaneSide(plane1, 2, 2), 0.01)
11277: stepName = "helpers.CheckFeature"
11278: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11279: stepName = "model.ExtrudedProtrusions.Item"
11280: feature12 = model.ExtrudedProtrusions.Item(1)
11281: stepName = "helpers.BasePlane"
11282: plane13 = BasePlane(doc, "XY")
11283: stepName = "doc.ProfileSets.Add"
11284: ps14 = doc.ProfileSets.Add()
11285: stepName = "ps14.Profiles.Add"
11286: profile15 = ps14.Profiles.Add(plane13)
11287: stepName = "profile15.Circles2d.AddByCenterRadius"
11288: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
11289: stepName = "profile15.Relations2d.AddFix"
11290: profile15.Relations2d.AddFix(circle16)
11291: stepName = "profile15.Dimensions.Constraint"
11292: profile15.Dimensions.Constraint = False
11293: stepName = "profile15.Dimensions.AddCircularDiameter"
11294: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
11295: stepName = "profile15.End"
11296: validation18 = profile15.[End](12)
11297: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
11298: stepName = "profile15.Visible"
11299: profile15.Visible = False
11300: stepName = "helpers.BodyVolume"
11301: volume20 = BodyVolume(doc)
11302: stepName = "model.ExtrudedCutouts.AddThroughAll"
11303: feature19 = model.ExtrudedCutouts.AddThroughAll(profile15, 1, PlaneSide(plane13, 2, 2))
11304: stepName = "helpers.CheckFeature"
11305: CheckFeature(doc, feature19, volume20, "change", "model.ExtrudedCutouts.AddThroughAll", False)
            Case "E03a"
11307: stepName = "helpers.BasePlane"
11308: plane1 = BasePlane(doc, "XY")
11309: stepName = "doc.ProfileSets.Add"
11310: ps2 = doc.ProfileSets.Add()
11311: stepName = "ps2.Profiles.Add"
11312: profile3 = ps2.Profiles.Add(plane1)
11313: stepName = "profile3.Lines2d.AddBy2Points"
11314: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
11315: stepName = "profile3.Lines2d.AddBy2Points"
11316: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
11317: stepName = "profile3.Lines2d.AddBy2Points"
11318: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
11319: stepName = "profile3.Lines2d.AddBy2Points"
11320: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11321: stepName = "profile3.Relations2d.AddKeypoint"
11322: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11323: stepName = "profile3.Relations2d.AddKeypoint"
11324: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11325: stepName = "profile3.Relations2d.AddKeypoint"
11326: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11327: stepName = "profile3.Relations2d.AddKeypoint"
11328: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11329: stepName = "profile3.Relations2d.AddFix"
11330: profile3.Relations2d.AddFix(line4)
11331: stepName = "profile3.Relations2d.AddFix"
11332: profile3.Relations2d.AddFix(line6)
11333: stepName = "profile3.Dimensions.Constraint"
11334: profile3.Dimensions.Constraint = False
11335: stepName = "profile3.Dimensions.AddLength"
11336: dimension8 = profile3.Dimensions.AddLength(line4)
11337: stepName = "profile3.Dimensions.AddLength"
11338: dimension9 = profile3.Dimensions.AddLength(line5)
11339: stepName = "profile3.End"
11340: validation10 = profile3.[End](12)
11341: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11342: stepName = "profile3.Visible"
11343: profile3.Visible = False
11344: stepName = "helpers.BodyVolume"
11345: volume11 = BodyVolume(doc)
11346: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11347: array205 = TypedArray("Profile", New Object() {profile3})
11348: model = doc.Models.AddFiniteExtrudedProtrusion(1, array205, PlaneSide(plane1, 2, 2), 0.01)
11349: stepName = "helpers.CheckFeature"
11350: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11351: stepName = "model.ExtrudedProtrusions.Item"
11352: feature12 = model.ExtrudedProtrusions.Item(1)
11353: stepName = "helpers.BasePlane"
11354: plane13 = BasePlane(doc, "YZ")
11355: stepName = "doc.RefPlanes.AddParallelByDistance"
11356: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
11357: stepName = "helpers.BasePlane"
11358: plane15 = BasePlane(doc, "YZ")
11359: stepName = "doc.RefPlanes.AddParallelByDistance"
11360: plane16 = doc.RefPlanes.AddParallelByDistance(plane15, 0.03, PlaneSide(plane15, 0, 2))
11361: stepName = "helpers.SplitBody"
11362: SplitBody(doc, model, plane16)
            Case "E03b"
11364: stepName = "helpers.BasePlane"
11365: plane1 = BasePlane(doc, "XY")
11366: stepName = "doc.ProfileSets.Add"
11367: ps2 = doc.ProfileSets.Add()
11368: stepName = "ps2.Profiles.Add"
11369: profile3 = ps2.Profiles.Add(plane1)
11370: stepName = "profile3.Lines2d.AddBy2Points"
11371: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
11372: stepName = "profile3.Lines2d.AddBy2Points"
11373: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
11374: stepName = "profile3.Lines2d.AddBy2Points"
11375: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
11376: stepName = "profile3.Lines2d.AddBy2Points"
11377: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11378: stepName = "profile3.Relations2d.AddKeypoint"
11379: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11380: stepName = "profile3.Relations2d.AddKeypoint"
11381: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11382: stepName = "profile3.Relations2d.AddKeypoint"
11383: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11384: stepName = "profile3.Relations2d.AddKeypoint"
11385: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11386: stepName = "profile3.Relations2d.AddFix"
11387: profile3.Relations2d.AddFix(line4)
11388: stepName = "profile3.Relations2d.AddFix"
11389: profile3.Relations2d.AddFix(line6)
11390: stepName = "profile3.Dimensions.Constraint"
11391: profile3.Dimensions.Constraint = False
11392: stepName = "profile3.Dimensions.AddLength"
11393: dimension8 = profile3.Dimensions.AddLength(line4)
11394: stepName = "profile3.Dimensions.AddLength"
11395: dimension9 = profile3.Dimensions.AddLength(line5)
11396: stepName = "profile3.End"
11397: validation10 = profile3.[End](12)
11398: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11399: stepName = "profile3.Visible"
11400: profile3.Visible = False
11401: stepName = "helpers.BodyVolume"
11402: volume11 = BodyVolume(doc)
11403: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11404: array206 = TypedArray("Profile", New Object() {profile3})
11405: model = doc.Models.AddFiniteExtrudedProtrusion(1, array206, PlaneSide(plane1, 2, 2), 0.01)
11406: stepName = "helpers.CheckFeature"
11407: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11408: stepName = "model.ExtrudedProtrusions.Item"
11409: feature12 = model.ExtrudedProtrusions.Item(1)
11410: stepName = "helpers.BasePlane"
11411: plane13 = BasePlane(doc, "YZ")
11412: stepName = "doc.RefPlanes.AddParallelByDistance"
11413: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
11414: stepName = "helpers.BodyVolume"
11415: volume15 = BodyVolume(doc)
11416: stepName = "helpers.BasePlane"
11417: plane16 = BasePlane(doc, "YZ")
11418: stepName = "doc.RefPlanes.AddParallelByDistance"
11419: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 0, 2))
11420: stepName = "helpers.TrimBody"
11421: TrimBody(model, plane17, 5)
11422: stepName = "helpers.CheckFeature"
11423: CheckFeature(doc, model, volume15, "change", "trim", True)
            Case "E03c"
11425: stepName = "helpers.BasePlane"
11426: plane1 = BasePlane(doc, "XY")
11427: stepName = "doc.ProfileSets.Add"
11428: ps2 = doc.ProfileSets.Add()
11429: stepName = "ps2.Profiles.Add"
11430: profile3 = ps2.Profiles.Add(plane1)
11431: stepName = "profile3.Lines2d.AddBy2Points"
11432: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
11433: stepName = "profile3.Lines2d.AddBy2Points"
11434: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
11435: stepName = "profile3.Lines2d.AddBy2Points"
11436: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
11437: stepName = "profile3.Lines2d.AddBy2Points"
11438: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11439: stepName = "profile3.Relations2d.AddKeypoint"
11440: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11441: stepName = "profile3.Relations2d.AddKeypoint"
11442: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11443: stepName = "profile3.Relations2d.AddKeypoint"
11444: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11445: stepName = "profile3.Relations2d.AddKeypoint"
11446: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11447: stepName = "profile3.Relations2d.AddFix"
11448: profile3.Relations2d.AddFix(line4)
11449: stepName = "profile3.Relations2d.AddFix"
11450: profile3.Relations2d.AddFix(line6)
11451: stepName = "profile3.Dimensions.Constraint"
11452: profile3.Dimensions.Constraint = False
11453: stepName = "profile3.Dimensions.AddLength"
11454: dimension8 = profile3.Dimensions.AddLength(line4)
11455: stepName = "profile3.Dimensions.AddLength"
11456: dimension9 = profile3.Dimensions.AddLength(line5)
11457: stepName = "profile3.End"
11458: validation10 = profile3.[End](12)
11459: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11460: stepName = "profile3.Visible"
11461: profile3.Visible = False
11462: stepName = "helpers.BodyVolume"
11463: volume11 = BodyVolume(doc)
11464: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11465: array207 = TypedArray("Profile", New Object() {profile3})
11466: model = doc.Models.AddFiniteExtrudedProtrusion(1, array207, PlaneSide(plane1, 2, 2), 0.01)
11467: stepName = "helpers.CheckFeature"
11468: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11469: stepName = "model.ExtrudedProtrusions.Item"
11470: feature12 = model.ExtrudedProtrusions.Item(1)
11471: stepName = "helpers.BasePlane"
11472: plane13 = BasePlane(doc, "YZ")
11473: stepName = "doc.RefPlanes.AddParallelByDistance"
11474: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
11475: stepName = "helpers.BodyVolume"
11476: volume15 = BodyVolume(doc)
11477: stepName = "helpers.BasePlane"
11478: plane16 = BasePlane(doc, "YZ")
11479: stepName = "doc.RefPlanes.AddParallelByDistance"
11480: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 0, 2))
11481: stepName = "helpers.TrimBody"
11482: TrimBody(model, plane17, 4)
11483: stepName = "helpers.CheckFeature"
11484: CheckFeature(doc, model, volume15, "change", "trim", True)
            Case "E03d"
11486: stepName = "helpers.BasePlane"
11487: plane1 = BasePlane(doc, "XY")
11488: stepName = "doc.ProfileSets.Add"
11489: ps2 = doc.ProfileSets.Add()
11490: stepName = "ps2.Profiles.Add"
11491: profile3 = ps2.Profiles.Add(plane1)
11492: stepName = "profile3.Lines2d.AddBy2Points"
11493: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
11494: stepName = "profile3.Lines2d.AddBy2Points"
11495: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
11496: stepName = "profile3.Lines2d.AddBy2Points"
11497: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
11498: stepName = "profile3.Lines2d.AddBy2Points"
11499: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11500: stepName = "profile3.Relations2d.AddKeypoint"
11501: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11502: stepName = "profile3.Relations2d.AddKeypoint"
11503: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11504: stepName = "profile3.Relations2d.AddKeypoint"
11505: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11506: stepName = "profile3.Relations2d.AddKeypoint"
11507: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11508: stepName = "profile3.Relations2d.AddFix"
11509: profile3.Relations2d.AddFix(line4)
11510: stepName = "profile3.Relations2d.AddFix"
11511: profile3.Relations2d.AddFix(line6)
11512: stepName = "profile3.Dimensions.Constraint"
11513: profile3.Dimensions.Constraint = False
11514: stepName = "profile3.Dimensions.AddLength"
11515: dimension8 = profile3.Dimensions.AddLength(line4)
11516: stepName = "profile3.Dimensions.AddLength"
11517: dimension9 = profile3.Dimensions.AddLength(line5)
11518: stepName = "profile3.End"
11519: validation10 = profile3.[End](12)
11520: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11521: stepName = "profile3.Visible"
11522: profile3.Visible = False
11523: stepName = "helpers.BodyVolume"
11524: volume11 = BodyVolume(doc)
11525: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11526: array208 = TypedArray("Profile", New Object() {profile3})
11527: model = doc.Models.AddFiniteExtrudedProtrusion(1, array208, PlaneSide(plane1, 2, 2), 0.01)
11528: stepName = "helpers.CheckFeature"
11529: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11530: stepName = "model.ExtrudedProtrusions.Item"
11531: feature12 = model.ExtrudedProtrusions.Item(1)
11532: stepName = "helpers.BasePlane"
11533: plane13 = BasePlane(doc, "YZ")
11534: stepName = "doc.RefPlanes.AddParallelByDistance"
11535: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
11536: stepName = "helpers.FaceAt"
11537: face15 = FaceAt(model, 0.05, 0.03, 0.01, 0, 0, 1)
11538: stepName = "helpers.BasePlane"
11539: plane16 = BasePlane(doc, "YZ")
11540: stepName = "doc.RefPlanes.AddParallelByDistance"
11541: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 0, 2))
11542: stepName = "helpers.SplitFaceBy"
11543: SplitFaceBy(model, face15, plane17)
            Case "E03e"
11545: stepName = "helpers.BasePlane"
11546: plane1 = BasePlane(doc, "XY")
11547: stepName = "doc.ProfileSets.Add"
11548: ps2 = doc.ProfileSets.Add()
11549: stepName = "ps2.Profiles.Add"
11550: profile3 = ps2.Profiles.Add(plane1)
11551: stepName = "profile3.Lines2d.AddBy2Points"
11552: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
11553: stepName = "profile3.Lines2d.AddBy2Points"
11554: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
11555: stepName = "profile3.Lines2d.AddBy2Points"
11556: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
11557: stepName = "profile3.Lines2d.AddBy2Points"
11558: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11559: stepName = "profile3.Relations2d.AddKeypoint"
11560: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11561: stepName = "profile3.Relations2d.AddKeypoint"
11562: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11563: stepName = "profile3.Relations2d.AddKeypoint"
11564: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11565: stepName = "profile3.Relations2d.AddKeypoint"
11566: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11567: stepName = "profile3.Relations2d.AddFix"
11568: profile3.Relations2d.AddFix(line4)
11569: stepName = "profile3.Relations2d.AddFix"
11570: profile3.Relations2d.AddFix(line6)
11571: stepName = "profile3.Dimensions.Constraint"
11572: profile3.Dimensions.Constraint = False
11573: stepName = "profile3.Dimensions.AddLength"
11574: dimension8 = profile3.Dimensions.AddLength(line4)
11575: stepName = "profile3.Dimensions.AddLength"
11576: dimension9 = profile3.Dimensions.AddLength(line5)
11577: stepName = "profile3.End"
11578: validation10 = profile3.[End](12)
11579: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11580: stepName = "profile3.Visible"
11581: profile3.Visible = False
11582: stepName = "helpers.BodyVolume"
11583: volume11 = BodyVolume(doc)
11584: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11585: array209 = TypedArray("Profile", New Object() {profile3})
11586: model = doc.Models.AddFiniteExtrudedProtrusion(1, array209, PlaneSide(plane1, 2, 2), 0.01)
11587: stepName = "helpers.CheckFeature"
11588: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11589: stepName = "model.ExtrudedProtrusions.Item"
11590: feature12 = model.ExtrudedProtrusions.Item(1)
11591: stepName = "helpers.BasePlane"
11592: plane13 = BasePlane(doc, "YZ")
11593: stepName = "doc.RefPlanes.AddParallelByDistance"
11594: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
11595: stepName = "helpers.BasePlane"
11596: plane15 = BasePlane(doc, "XY")
11597: stepName = "doc.ProfileSets.Add"
11598: ps16 = doc.ProfileSets.Add()
11599: stepName = "ps16.Profiles.Add"
11600: profile17 = ps16.Profiles.Add(plane15)
11601: stepName = "profile17.Lines2d.AddBy2Points"
11602: line18 = profile17.Lines2d.AddBy2Points(Coordinate(profile17, 0.03, -0.01, 0.0, 0), Coordinate(profile17, 0.03, -0.01, 0.0, 1), Coordinate(profile17, 0.03, 0.07, 0.0, 0), Coordinate(profile17, 0.03, 0.07, 0.0, 1))
11603: stepName = "profile17.Dimensions.Constraint"
11604: profile17.Dimensions.Constraint = False
11605: stepName = "profile17.Dimensions.AddLength"
11606: dimension19 = profile17.Dimensions.AddLength(line18)
11607: stepName = "profile17.Relations2d.AddFix"
11608: profile17.Relations2d.AddFix(line18)
11609: stepName = "profile17.End"
11610: validation20 = profile17.[End](12)
11611: If CInt(validation20) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation20))
11612: stepName = "profile17.Visible"
11613: profile17.Visible = False
11614: stepName = "helpers.SurfaceBody"
11615: surface21 = SurfaceBody(doc, profile17, PlaneSide(plane15, 2, 3), 0.03)
11616: stepName = "helpers.SplitBody"
11617: SplitBody(doc, model, surface21)
            Case "F01a"
11619: stepName = "helpers.BasePlane"
11620: plane1 = BasePlane(doc, "XY")
11621: stepName = "doc.ProfileSets.Add"
11622: ps2 = doc.ProfileSets.Add()
11623: stepName = "ps2.Profiles.Add"
11624: profile3 = ps2.Profiles.Add(plane1)
11625: stepName = "profile3.Lines2d.AddBy2Points"
11626: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11627: stepName = "profile3.Lines2d.AddBy2Points"
11628: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11629: stepName = "profile3.Lines2d.AddBy2Points"
11630: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11631: stepName = "profile3.Lines2d.AddBy2Points"
11632: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11633: stepName = "profile3.Relations2d.AddKeypoint"
11634: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11635: stepName = "profile3.Relations2d.AddKeypoint"
11636: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11637: stepName = "profile3.Relations2d.AddKeypoint"
11638: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11639: stepName = "profile3.Relations2d.AddKeypoint"
11640: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11641: stepName = "profile3.Relations2d.AddFix"
11642: profile3.Relations2d.AddFix(line4)
11643: stepName = "profile3.Relations2d.AddFix"
11644: profile3.Relations2d.AddFix(line6)
11645: stepName = "profile3.Dimensions.Constraint"
11646: profile3.Dimensions.Constraint = False
11647: stepName = "profile3.Dimensions.AddLength"
11648: dimension8 = profile3.Dimensions.AddLength(line4)
11649: stepName = "profile3.Dimensions.AddLength"
11650: dimension9 = profile3.Dimensions.AddLength(line5)
11651: stepName = "profile3.End"
11652: validation10 = profile3.[End](12)
11653: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11654: stepName = "profile3.Visible"
11655: profile3.Visible = False
11656: stepName = "helpers.BodyVolume"
11657: volume11 = BodyVolume(doc)
11658: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11659: array210 = TypedArray("Profile", New Object() {profile3})
11660: model = doc.Models.AddFiniteExtrudedProtrusion(1, array210, PlaneSide(plane1, 2, 2), 0.01)
11661: stepName = "helpers.CheckFeature"
11662: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11663: stepName = "model.ExtrudedProtrusions.Item"
11664: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F01b"
11666: stepName = "helpers.BasePlane"
11667: plane1 = BasePlane(doc, "XY")
11668: stepName = "doc.ProfileSets.Add"
11669: ps2 = doc.ProfileSets.Add()
11670: stepName = "ps2.Profiles.Add"
11671: profile3 = ps2.Profiles.Add(plane1)
11672: stepName = "profile3.Lines2d.AddBy2Points"
11673: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11674: stepName = "profile3.Lines2d.AddBy2Points"
11675: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11676: stepName = "profile3.Lines2d.AddBy2Points"
11677: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11678: stepName = "profile3.Lines2d.AddBy2Points"
11679: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11680: stepName = "profile3.Relations2d.AddKeypoint"
11681: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11682: stepName = "profile3.Relations2d.AddKeypoint"
11683: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11684: stepName = "profile3.Relations2d.AddKeypoint"
11685: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11686: stepName = "profile3.Relations2d.AddKeypoint"
11687: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11688: stepName = "profile3.Relations2d.AddFix"
11689: profile3.Relations2d.AddFix(line4)
11690: stepName = "profile3.Relations2d.AddFix"
11691: profile3.Relations2d.AddFix(line6)
11692: stepName = "profile3.Dimensions.Constraint"
11693: profile3.Dimensions.Constraint = False
11694: stepName = "profile3.Dimensions.AddLength"
11695: dimension8 = profile3.Dimensions.AddLength(line4)
11696: stepName = "profile3.Dimensions.AddLength"
11697: dimension9 = profile3.Dimensions.AddLength(line5)
11698: stepName = "profile3.End"
11699: validation10 = profile3.[End](12)
11700: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11701: stepName = "profile3.Visible"
11702: profile3.Visible = False
11703: stepName = "helpers.BodyVolume"
11704: volume11 = BodyVolume(doc)
11705: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11706: array211 = TypedArray("Profile", New Object() {profile3})
11707: model = doc.Models.AddFiniteExtrudedProtrusion(1, array211, PlaneSide(plane1, 2, 2), 0.012)
11708: stepName = "helpers.CheckFeature"
11709: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11710: stepName = "model.ExtrudedProtrusions.Item"
11711: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F04a"
11713: stepName = "helpers.BasePlane"
11714: plane1 = BasePlane(doc, "XY")
11715: stepName = "doc.ProfileSets.Add"
11716: ps2 = doc.ProfileSets.Add()
11717: stepName = "ps2.Profiles.Add"
11718: profile3 = ps2.Profiles.Add(plane1)
11719: stepName = "profile3.Lines2d.AddBy2Points"
11720: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11721: stepName = "profile3.Lines2d.AddBy2Points"
11722: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11723: stepName = "profile3.Lines2d.AddBy2Points"
11724: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11725: stepName = "profile3.Lines2d.AddBy2Points"
11726: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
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
11739: stepName = "profile3.Dimensions.Constraint"
11740: profile3.Dimensions.Constraint = False
11741: stepName = "profile3.Dimensions.AddLength"
11742: dimension8 = profile3.Dimensions.AddLength(line4)
11743: stepName = "profile3.Dimensions.AddLength"
11744: dimension9 = profile3.Dimensions.AddLength(line5)
11745: stepName = "profile3.End"
11746: validation10 = profile3.[End](12)
11747: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11748: stepName = "profile3.Visible"
11749: profile3.Visible = False
11750: stepName = "helpers.BodyVolume"
11751: volume11 = BodyVolume(doc)
11752: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11753: array212 = TypedArray("Profile", New Object() {profile3})
11754: model = doc.Models.AddFiniteExtrudedProtrusion(1, array212, PlaneSide(plane1, 2, 2), 0.01)
11755: stepName = "helpers.CheckFeature"
11756: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11757: stepName = "model.ExtrudedProtrusions.Item"
11758: feature12 = model.ExtrudedProtrusions.Item(1)
11759: stepName = "helpers.FaceAt"
11760: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
11761: stepName = "doc.RefPlanes.AddParallelByDistance"
11762: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
11763: stepName = "doc.ProfileSets.Add"
11764: ps15 = doc.ProfileSets.Add()
11765: stepName = "ps15.Profiles.Add"
11766: profile16 = ps15.Profiles.Add(plane14)
11767: stepName = "profile16.Holes2d.Add"
11768: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
11769: stepName = "profile16.End"
11770: validation18 = profile16.[End](1)
11771: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
11772: stepName = "profile16.Visible"
11773: profile16.Visible = False
11774: stepName = "doc.HoleDataCollection.Add"
11775: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
11776: stepName = "helpers.BodyVolume"
11777: volume21 = BodyVolume(doc)
11778: stepName = "model.Holes.AddThroughAll"
11779: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
11780: stepName = "helpers.CheckFeature"
11781: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "F04b"
11783: stepName = "helpers.BasePlane"
11784: plane1 = BasePlane(doc, "XY")
11785: stepName = "doc.ProfileSets.Add"
11786: ps2 = doc.ProfileSets.Add()
11787: stepName = "ps2.Profiles.Add"
11788: profile3 = ps2.Profiles.Add(plane1)
11789: stepName = "profile3.Lines2d.AddBy2Points"
11790: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11791: stepName = "profile3.Lines2d.AddBy2Points"
11792: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11793: stepName = "profile3.Lines2d.AddBy2Points"
11794: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11795: stepName = "profile3.Lines2d.AddBy2Points"
11796: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11797: stepName = "profile3.Relations2d.AddKeypoint"
11798: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11799: stepName = "profile3.Relations2d.AddKeypoint"
11800: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11801: stepName = "profile3.Relations2d.AddKeypoint"
11802: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11803: stepName = "profile3.Relations2d.AddKeypoint"
11804: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11805: stepName = "profile3.Relations2d.AddFix"
11806: profile3.Relations2d.AddFix(line4)
11807: stepName = "profile3.Relations2d.AddFix"
11808: profile3.Relations2d.AddFix(line6)
11809: stepName = "profile3.Dimensions.Constraint"
11810: profile3.Dimensions.Constraint = False
11811: stepName = "profile3.Dimensions.AddLength"
11812: dimension8 = profile3.Dimensions.AddLength(line4)
11813: stepName = "profile3.Dimensions.AddLength"
11814: dimension9 = profile3.Dimensions.AddLength(line5)
11815: stepName = "profile3.End"
11816: validation10 = profile3.[End](12)
11817: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11818: stepName = "profile3.Visible"
11819: profile3.Visible = False
11820: stepName = "helpers.BodyVolume"
11821: volume11 = BodyVolume(doc)
11822: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11823: array213 = TypedArray("Profile", New Object() {profile3})
11824: model = doc.Models.AddFiniteExtrudedProtrusion(1, array213, PlaneSide(plane1, 2, 2), 0.01)
11825: stepName = "helpers.CheckFeature"
11826: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11827: stepName = "model.ExtrudedProtrusions.Item"
11828: feature12 = model.ExtrudedProtrusions.Item(1)
11829: stepName = "helpers.FaceAt"
11830: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
11831: stepName = "doc.RefPlanes.AddParallelByDistance"
11832: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
11833: stepName = "doc.ProfileSets.Add"
11834: ps15 = doc.ProfileSets.Add()
11835: stepName = "ps15.Profiles.Add"
11836: profile16 = ps15.Profiles.Add(plane14)
11837: stepName = "profile16.Holes2d.Add"
11838: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
11839: stepName = "profile16.End"
11840: validation18 = profile16.[End](1)
11841: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
11842: stepName = "profile16.Visible"
11843: profile16.Visible = False
11844: stepName = "doc.HoleDataCollection.Add"
11845: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igCounterboreHole"), 0.005, 0.009, 0.003, 0.0, 0.0, 0)
11846: stepName = "helpers.BodyVolume"
11847: volume21 = BodyVolume(doc)
11848: stepName = "model.Holes.AddThroughAll"
11849: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
11850: stepName = "helpers.CheckFeature"
11851: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "F04c"
11853: stepName = "helpers.BasePlane"
11854: plane1 = BasePlane(doc, "XY")
11855: stepName = "doc.ProfileSets.Add"
11856: ps2 = doc.ProfileSets.Add()
11857: stepName = "ps2.Profiles.Add"
11858: profile3 = ps2.Profiles.Add(plane1)
11859: stepName = "profile3.Lines2d.AddBy2Points"
11860: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11861: stepName = "profile3.Lines2d.AddBy2Points"
11862: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11863: stepName = "profile3.Lines2d.AddBy2Points"
11864: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11865: stepName = "profile3.Lines2d.AddBy2Points"
11866: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11867: stepName = "profile3.Relations2d.AddKeypoint"
11868: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11869: stepName = "profile3.Relations2d.AddKeypoint"
11870: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11871: stepName = "profile3.Relations2d.AddKeypoint"
11872: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11873: stepName = "profile3.Relations2d.AddKeypoint"
11874: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11875: stepName = "profile3.Relations2d.AddFix"
11876: profile3.Relations2d.AddFix(line4)
11877: stepName = "profile3.Relations2d.AddFix"
11878: profile3.Relations2d.AddFix(line6)
11879: stepName = "profile3.Dimensions.Constraint"
11880: profile3.Dimensions.Constraint = False
11881: stepName = "profile3.Dimensions.AddLength"
11882: dimension8 = profile3.Dimensions.AddLength(line4)
11883: stepName = "profile3.Dimensions.AddLength"
11884: dimension9 = profile3.Dimensions.AddLength(line5)
11885: stepName = "profile3.End"
11886: validation10 = profile3.[End](12)
11887: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11888: stepName = "profile3.Visible"
11889: profile3.Visible = False
11890: stepName = "helpers.BodyVolume"
11891: volume11 = BodyVolume(doc)
11892: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11893: array214 = TypedArray("Profile", New Object() {profile3})
11894: model = doc.Models.AddFiniteExtrudedProtrusion(1, array214, PlaneSide(plane1, 2, 2), 0.01)
11895: stepName = "helpers.CheckFeature"
11896: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11897: stepName = "model.ExtrudedProtrusions.Item"
11898: feature12 = model.ExtrudedProtrusions.Item(1)
11899: stepName = "helpers.FaceAt"
11900: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
11901: stepName = "doc.RefPlanes.AddParallelByDistance"
11902: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
11903: stepName = "doc.ProfileSets.Add"
11904: ps15 = doc.ProfileSets.Add()
11905: stepName = "ps15.Profiles.Add"
11906: profile16 = ps15.Profiles.Add(plane14)
11907: stepName = "profile16.Holes2d.Add"
11908: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
11909: stepName = "profile16.End"
11910: validation18 = profile16.[End](1)
11911: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
11912: stepName = "profile16.Visible"
11913: profile16.Visible = False
11914: stepName = "doc.HoleDataCollection.Add"
11915: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
11916: stepName = "helpers.BodyVolume"
11917: volume21 = BodyVolume(doc)
11918: stepName = "model.Holes.AddFinite"
11919: hole20 = model.Holes.AddFinite(profile16, 1, 0.006, holedata19)
11920: stepName = "helpers.CheckFeature"
11921: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddFinite", False)
            Case "F04d"
11923: stepName = "helpers.BasePlane"
11924: plane1 = BasePlane(doc, "XY")
11925: stepName = "doc.ProfileSets.Add"
11926: ps2 = doc.ProfileSets.Add()
11927: stepName = "ps2.Profiles.Add"
11928: profile3 = ps2.Profiles.Add(plane1)
11929: stepName = "profile3.Lines2d.AddBy2Points"
11930: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11931: stepName = "profile3.Lines2d.AddBy2Points"
11932: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11933: stepName = "profile3.Lines2d.AddBy2Points"
11934: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11935: stepName = "profile3.Lines2d.AddBy2Points"
11936: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11937: stepName = "profile3.Relations2d.AddKeypoint"
11938: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11939: stepName = "profile3.Relations2d.AddKeypoint"
11940: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11941: stepName = "profile3.Relations2d.AddKeypoint"
11942: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11943: stepName = "profile3.Relations2d.AddKeypoint"
11944: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11945: stepName = "profile3.Relations2d.AddFix"
11946: profile3.Relations2d.AddFix(line4)
11947: stepName = "profile3.Relations2d.AddFix"
11948: profile3.Relations2d.AddFix(line6)
11949: stepName = "profile3.Dimensions.Constraint"
11950: profile3.Dimensions.Constraint = False
11951: stepName = "profile3.Dimensions.AddLength"
11952: dimension8 = profile3.Dimensions.AddLength(line4)
11953: stepName = "profile3.Dimensions.AddLength"
11954: dimension9 = profile3.Dimensions.AddLength(line5)
11955: stepName = "profile3.End"
11956: validation10 = profile3.[End](12)
11957: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11958: stepName = "profile3.Visible"
11959: profile3.Visible = False
11960: stepName = "helpers.BodyVolume"
11961: volume11 = BodyVolume(doc)
11962: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11963: array215 = TypedArray("Profile", New Object() {profile3})
11964: model = doc.Models.AddFiniteExtrudedProtrusion(1, array215, PlaneSide(plane1, 2, 2), 0.01)
11965: stepName = "helpers.CheckFeature"
11966: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11967: stepName = "model.ExtrudedProtrusions.Item"
11968: feature12 = model.ExtrudedProtrusions.Item(1)
11969: stepName = "helpers.FaceAt"
11970: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
11971: stepName = "doc.RefPlanes.AddParallelByDistance"
11972: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
11973: stepName = "doc.ProfileSets.Add"
11974: ps15 = doc.ProfileSets.Add()
11975: stepName = "ps15.Profiles.Add"
11976: profile16 = ps15.Profiles.Add(plane14)
11977: stepName = "profile16.Holes2d.Add"
11978: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
11979: stepName = "profile16.End"
11980: validation18 = profile16.[End](1)
11981: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
11982: stepName = "profile16.Visible"
11983: profile16.Visible = False
11984: stepName = "doc.HoleDataCollection.Add"
11985: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
11986: stepName = "helpers.FaceAt"
11987: face21 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
11988: stepName = "helpers.FaceAt"
11989: face22 = FaceAt(model, 0.0, 0.0, 0.0, 0, 0, -1)
11990: stepName = "helpers.BodyVolume"
11991: volume23 = BodyVolume(doc)
11992: stepName = "model.Holes.AddFromTo"
11993: hole20 = model.Holes.AddFromTo(profile16, face21, face22, holedata19)
11994: stepName = "helpers.CheckFeature"
11995: CheckFeature(doc, hole20, volume23, "change", "model.Holes.AddFromTo", False)
            Case "F04e"
11997: stepName = "helpers.BasePlane"
11998: plane1 = BasePlane(doc, "XY")
11999: stepName = "doc.ProfileSets.Add"
12000: ps2 = doc.ProfileSets.Add()
12001: stepName = "ps2.Profiles.Add"
12002: profile3 = ps2.Profiles.Add(plane1)
12003: stepName = "profile3.Lines2d.AddBy2Points"
12004: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
12005: stepName = "profile3.Lines2d.AddBy2Points"
12006: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
12007: stepName = "profile3.Lines2d.AddBy2Points"
12008: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12009: stepName = "profile3.Lines2d.AddBy2Points"
12010: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12011: stepName = "profile3.Relations2d.AddKeypoint"
12012: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12013: stepName = "profile3.Relations2d.AddKeypoint"
12014: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12015: stepName = "profile3.Relations2d.AddKeypoint"
12016: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12017: stepName = "profile3.Relations2d.AddKeypoint"
12018: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12019: stepName = "profile3.Relations2d.AddFix"
12020: profile3.Relations2d.AddFix(line4)
12021: stepName = "profile3.Relations2d.AddFix"
12022: profile3.Relations2d.AddFix(line6)
12023: stepName = "profile3.Dimensions.Constraint"
12024: profile3.Dimensions.Constraint = False
12025: stepName = "profile3.Dimensions.AddLength"
12026: dimension8 = profile3.Dimensions.AddLength(line4)
12027: stepName = "profile3.Dimensions.AddLength"
12028: dimension9 = profile3.Dimensions.AddLength(line5)
12029: stepName = "profile3.End"
12030: validation10 = profile3.[End](12)
12031: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12032: stepName = "profile3.Visible"
12033: profile3.Visible = False
12034: stepName = "helpers.BodyVolume"
12035: volume11 = BodyVolume(doc)
12036: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12037: array216 = TypedArray("Profile", New Object() {profile3})
12038: model = doc.Models.AddFiniteExtrudedProtrusion(1, array216, PlaneSide(plane1, 2, 2), 0.01)
12039: stepName = "helpers.CheckFeature"
12040: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12041: stepName = "model.ExtrudedProtrusions.Item"
12042: feature12 = model.ExtrudedProtrusions.Item(1)
12043: stepName = "helpers.FaceAt"
12044: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
12045: stepName = "doc.RefPlanes.AddParallelByDistance"
12046: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12047: stepName = "doc.ProfileSets.Add"
12048: ps15 = doc.ProfileSets.Add()
12049: stepName = "ps15.Profiles.Add"
12050: profile16 = ps15.Profiles.Add(plane14)
12051: stepName = "profile16.Holes2d.Add"
12052: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
12053: stepName = "profile16.End"
12054: validation18 = profile16.[End](1)
12055: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
12056: stepName = "profile16.Visible"
12057: profile16.Visible = False
12058: stepName = "doc.HoleDataCollection.Add"
12059: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 118)
12060: stepName = "helpers.BodyVolume"
12061: volume21 = BodyVolume(doc)
12062: stepName = "model.Holes.AddFinite"
12063: hole20 = model.Holes.AddFinite(profile16, 1, 0.006, holedata19)
12064: stepName = "helpers.CheckFeature"
12065: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddFinite", False)
            Case "F10a"
12067: stepName = "helpers.ComponentFile"
12068: filename1 = ComponentFile(doc, "F10a-block")
12069: stepName = "doc.Occurrences.AddByFilename"
12070: occurrence2 = doc.Occurrences.AddByFilename(filename1)
12071: stepName = "helpers.ClearInitialRelations"
12072: ClearInitialRelations(occurrence2)
12073: stepName = "occurrence2.PutTransform"
12074: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
12075: stepName = "doc.Relations3d.AddGround"
12076: ground3 = doc.Relations3d.AddGround(occurrence2)
12077: stepName = "helpers.ComponentFile"
12078: filename4 = ComponentFile(doc, "F10a-pin")
12079: stepName = "doc.Occurrences.AddByFilename"
12080: occurrence5 = doc.Occurrences.AddByFilename(filename4)
12081: stepName = "helpers.ClearInitialRelations"
12082: ClearInitialRelations(occurrence5)
12083: stepName = "occurrence5.PutTransform"
12084: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
12085: stepName = "helpers.FusionJoint"
12086: FusionJoint(doc, occurrence2, occurrence5, "rigid", 0.0)
12087: stepName = "helpers.CheckAssembly"
12088: CheckAssembly(doc, 2, 4, 3)
            Case "F10b"
12090: stepName = "helpers.ComponentFile"
12091: filename1 = ComponentFile(doc, "F10b-block")
12092: stepName = "doc.Occurrences.AddByFilename"
12093: occurrence2 = doc.Occurrences.AddByFilename(filename1)
12094: stepName = "helpers.ClearInitialRelations"
12095: ClearInitialRelations(occurrence2)
12096: stepName = "occurrence2.PutTransform"
12097: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
12098: stepName = "doc.Relations3d.AddGround"
12099: ground3 = doc.Relations3d.AddGround(occurrence2)
12100: stepName = "helpers.ComponentFile"
12101: filename4 = ComponentFile(doc, "F10b-pin")
12102: stepName = "doc.Occurrences.AddByFilename"
12103: occurrence5 = doc.Occurrences.AddByFilename(filename4)
12104: stepName = "helpers.ClearInitialRelations"
12105: ClearInitialRelations(occurrence5)
12106: stepName = "occurrence5.PutTransform"
12107: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
12108: stepName = "helpers.FusionJoint"
12109: FusionJoint(doc, occurrence2, occurrence5, "revolute", 0.0)
12110: stepName = "helpers.CheckAssembly"
12111: CheckAssembly(doc, 2, 3, 2)
            Case "F10c"
12113: stepName = "helpers.ComponentFile"
12114: filename1 = ComponentFile(doc, "F10c-block")
12115: stepName = "doc.Occurrences.AddByFilename"
12116: occurrence2 = doc.Occurrences.AddByFilename(filename1)
12117: stepName = "helpers.ClearInitialRelations"
12118: ClearInitialRelations(occurrence2)
12119: stepName = "occurrence2.PutTransform"
12120: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
12121: stepName = "doc.Relations3d.AddGround"
12122: ground3 = doc.Relations3d.AddGround(occurrence2)
12123: stepName = "helpers.ComponentFile"
12124: filename4 = ComponentFile(doc, "F10c-pin")
12125: stepName = "doc.Occurrences.AddByFilename"
12126: occurrence5 = doc.Occurrences.AddByFilename(filename4)
12127: stepName = "helpers.ClearInitialRelations"
12128: ClearInitialRelations(occurrence5)
12129: stepName = "occurrence5.PutTransform"
12130: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
12131: stepName = "helpers.FusionJoint"
12132: FusionJoint(doc, occurrence2, occurrence5, "slider", 0.0)
12133: stepName = "helpers.CheckAssembly"
12134: CheckAssembly(doc, 2, 3, 2)
            Case "F10d"
12136: stepName = "helpers.ComponentFile"
12137: filename1 = ComponentFile(doc, "F10d-block")
12138: stepName = "doc.Occurrences.AddByFilename"
12139: occurrence2 = doc.Occurrences.AddByFilename(filename1)
12140: stepName = "helpers.ClearInitialRelations"
12141: ClearInitialRelations(occurrence2)
12142: stepName = "occurrence2.PutTransform"
12143: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
12144: stepName = "doc.Relations3d.AddGround"
12145: ground3 = doc.Relations3d.AddGround(occurrence2)
12146: stepName = "helpers.ComponentFile"
12147: filename4 = ComponentFile(doc, "F10d-pin")
12148: stepName = "doc.Occurrences.AddByFilename"
12149: occurrence5 = doc.Occurrences.AddByFilename(filename4)
12150: stepName = "helpers.ClearInitialRelations"
12151: ClearInitialRelations(occurrence5)
12152: stepName = "occurrence5.PutTransform"
12153: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
12154: stepName = "helpers.FusionJoint"
12155: FusionJoint(doc, occurrence2, occurrence5, "rigid", 0.0)
12156: stepName = "ground3.Delete"
12157: ground3.Delete()
12158: stepName = "helpers.CheckAssembly"
12159: CheckAssembly(doc, 2, 3, 3)
            Case "F10e"
12161: stepName = "helpers.ComponentFile"
12162: filename1 = ComponentFile(doc, "F10e-block")
12163: stepName = "doc.Occurrences.AddByFilename"
12164: occurrence2 = doc.Occurrences.AddByFilename(filename1)
12165: stepName = "helpers.ClearInitialRelations"
12166: ClearInitialRelations(occurrence2)
12167: stepName = "occurrence2.PutTransform"
12168: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
12169: stepName = "doc.Relations3d.AddGround"
12170: ground3 = doc.Relations3d.AddGround(occurrence2)
12171: stepName = "helpers.ComponentFile"
12172: filename4 = ComponentFile(doc, "F10e-pin")
12173: stepName = "doc.Occurrences.AddByFilename"
12174: occurrence5 = doc.Occurrences.AddByFilename(filename4)
12175: stepName = "helpers.ClearInitialRelations"
12176: ClearInitialRelations(occurrence5)
12177: stepName = "occurrence5.PutTransform"
12178: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
12179: stepName = "helpers.FusionJoint"
12180: FusionJoint(doc, occurrence2, occurrence5, "rigid", 0.0)
12181: stepName = "occurrence5.Visible"
12182: occurrence5.Visible = False
12183: stepName = "helpers.CheckAssembly"
12184: CheckAssembly(doc, 2, 4, 3)
            Case "F10f"
12186: stepName = "helpers.ComponentFile"
12187: filename1 = ComponentFile(doc, "F10f-block")
12188: stepName = "doc.Occurrences.AddByFilename"
12189: occurrence2 = doc.Occurrences.AddByFilename(filename1)
12190: stepName = "helpers.ClearInitialRelations"
12191: ClearInitialRelations(occurrence2)
12192: stepName = "occurrence2.PutTransform"
12193: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
12194: stepName = "doc.Relations3d.AddGround"
12195: ground3 = doc.Relations3d.AddGround(occurrence2)
12196: stepName = "helpers.ComponentFile"
12197: filename4 = ComponentFile(doc, "F10f-pin")
12198: stepName = "doc.Occurrences.AddByFilename"
12199: occurrence5 = doc.Occurrences.AddByFilename(filename4)
12200: stepName = "helpers.ClearInitialRelations"
12201: ClearInitialRelations(occurrence5)
12202: stepName = "occurrence5.PutTransform"
12203: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
12204: stepName = "helpers.FusionJoint"
12205: FusionJoint(doc, occurrence2, occurrence5, "slider", 0.0)
12206: stepName = "helpers.DriveJoint"
12207: DriveJoint(occurrence5, "slider", 0.005, 0)
12208: stepName = "helpers.CheckAssembly"
12209: CheckAssembly(doc, 2, 3, 2)
            Case "F10g"
12211: stepName = "helpers.ComponentFile"
12212: filename1 = ComponentFile(doc, "F10g-block")
12213: stepName = "doc.Occurrences.AddByFilename"
12214: occurrence2 = doc.Occurrences.AddByFilename(filename1)
12215: stepName = "helpers.ClearInitialRelations"
12216: ClearInitialRelations(occurrence2)
12217: stepName = "occurrence2.PutTransform"
12218: occurrence2.PutTransform(0, 0, 0, 0, 0, 0)
12219: stepName = "doc.Relations3d.AddGround"
12220: ground3 = doc.Relations3d.AddGround(occurrence2)
12221: stepName = "helpers.ComponentFile"
12222: filename4 = ComponentFile(doc, "F10g-pin")
12223: stepName = "doc.Occurrences.AddByFilename"
12224: occurrence5 = doc.Occurrences.AddByFilename(filename4)
12225: stepName = "helpers.ClearInitialRelations"
12226: ClearInitialRelations(occurrence5)
12227: stepName = "occurrence5.PutTransform"
12228: occurrence5.PutTransform(0, 0, 0, 0, 0, 0)
12229: stepName = "helpers.FusionJoint"
12230: FusionJoint(doc, occurrence2, occurrence5, "revolute", 0.0)
12231: stepName = "helpers.DriveJoint"
12232: DriveJoint(occurrence5, "revolute", 0.0, 90)
12233: stepName = "helpers.CheckAssembly"
12234: CheckAssembly(doc, 2, 3, 2)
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
12248: stepName = "helpers.BasePlane"
12249: plane1 = BasePlane(doc, "XZ")
12250: stepName = "doc.ProfileSets.Add"
12251: ps2 = doc.ProfileSets.Add()
12252: stepName = "ps2.Profiles.Add"
12253: profile3 = ps2.Profiles.Add(plane1)
12254: stepName = "profile3.Lines2d.AddBy2Points"
12255: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.0, 0.0, 0), Coordinate(profile3, 0.04, 0.0, 0.0, 1))
12256: stepName = "profile3.Dimensions.Constraint"
12257: profile3.Dimensions.Constraint = False
12258: stepName = "profile3.Dimensions.AddLength"
12259: dimension5 = profile3.Dimensions.AddLength(line4)
12260: stepName = "profile3.Lines2d.AddBy2Points"
12261: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.0, 0.0, 0), Coordinate(profile3, 0.04, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.0, 0.005, 0), Coordinate(profile3, 0.04, 0.0, 0.005, 1))
12262: stepName = "profile3.Dimensions.Constraint"
12263: profile3.Dimensions.Constraint = False
12264: stepName = "profile3.Dimensions.AddLength"
12265: dimension7 = profile3.Dimensions.AddLength(line6)
12266: stepName = "profile3.Lines2d.AddBy2Points"
12267: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.0, 0.005, 0), Coordinate(profile3, 0.04, 0.0, 0.005, 1), Coordinate(profile3, 0.005, 0.0, 0.005, 0), Coordinate(profile3, 0.005, 0.0, 0.005, 1))
12268: stepName = "profile3.Dimensions.Constraint"
12269: profile3.Dimensions.Constraint = False
12270: stepName = "profile3.Dimensions.AddLength"
12271: dimension9 = profile3.Dimensions.AddLength(line8)
12272: stepName = "profile3.Lines2d.AddBy2Points"
12273: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.0, 0.005, 0), Coordinate(profile3, 0.005, 0.0, 0.005, 1), Coordinate(profile3, 0.005, 0.0, 0.03, 0), Coordinate(profile3, 0.005, 0.0, 0.03, 1))
12274: stepName = "profile3.Dimensions.Constraint"
12275: profile3.Dimensions.Constraint = False
12276: stepName = "profile3.Dimensions.AddLength"
12277: dimension11 = profile3.Dimensions.AddLength(line10)
12278: stepName = "profile3.Lines2d.AddBy2Points"
12279: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.0, 0.03, 0), Coordinate(profile3, 0.005, 0.0, 0.03, 1), Coordinate(profile3, 0.0, 0.0, 0.03, 0), Coordinate(profile3, 0.0, 0.0, 0.03, 1))
12280: stepName = "profile3.Dimensions.Constraint"
12281: profile3.Dimensions.Constraint = False
12282: stepName = "profile3.Dimensions.AddLength"
12283: dimension13 = profile3.Dimensions.AddLength(line12)
12284: stepName = "profile3.Lines2d.AddBy2Points"
12285: line14 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.03, 0), Coordinate(profile3, 0.0, 0.0, 0.03, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
12286: stepName = "profile3.Dimensions.Constraint"
12287: profile3.Dimensions.Constraint = False
12288: stepName = "profile3.Dimensions.AddLength"
12289: dimension15 = profile3.Dimensions.AddLength(line14)
12290: stepName = "profile3.Relations2d.AddKeypoint"
12291: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
12292: stepName = "profile3.Relations2d.AddKeypoint"
12293: profile3.Relations2d.AddKeypoint(line6, 1, line8, 0)
12294: stepName = "profile3.Relations2d.AddKeypoint"
12295: profile3.Relations2d.AddKeypoint(line8, 1, line10, 0)
12296: stepName = "profile3.Relations2d.AddKeypoint"
12297: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
12298: stepName = "profile3.Relations2d.AddKeypoint"
12299: profile3.Relations2d.AddKeypoint(line12, 1, line14, 0)
12300: stepName = "profile3.Relations2d.AddFix"
12301: profile3.Relations2d.AddFix(line4)
12302: stepName = "profile3.End"
12303: validation16 = profile3.[End](12)
12304: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
12305: stepName = "profile3.Visible"
12306: profile3.Visible = False
12307: stepName = "helpers.BodyVolume"
12308: volume17 = BodyVolume(doc)
12309: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12310: array217 = TypedArray("Profile", New Object() {profile3})
12311: model = doc.Models.AddFiniteExtrudedProtrusion(1, array217, PlaneSide(plane1, 1, 2), 0.03)
12312: stepName = "helpers.CheckFeature"
12313: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12314: stepName = "model.ExtrudedProtrusions.Item"
12315: feature18 = model.ExtrudedProtrusions.Item(1)
12316: stepName = "helpers.FaceAt"
12317: face19 = FaceAt(model, 0.025, 0.015, 0.005, 0, 0, 1)
12318: stepName = "doc.RefPlanes.AddParallelByDistance"
12319: plane20 = doc.RefPlanes.AddParallelByDistance(face19, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12320: stepName = "doc.ProfileSets.Add"
12321: ps21 = doc.ProfileSets.Add()
12322: stepName = "ps21.Profiles.Add"
12323: profile22 = ps21.Profiles.Add(plane20)
12324: stepName = "profile22.Holes2d.Add"
12325: point23 = profile22.Holes2d.Add(Coordinate(profile22, 0.025, 0.015, 0.005, 0), Coordinate(profile22, 0.025, 0.015, 0.005, 1))
12326: stepName = "profile22.End"
12327: validation24 = profile22.[End](1)
12328: If CInt(validation24) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation24))
12329: stepName = "profile22.Visible"
12330: profile22.Visible = False
12331: stepName = "doc.HoleDataCollection.Add"
12332: holedata25 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
12333: stepName = "helpers.BodyVolume"
12334: volume27 = BodyVolume(doc)
12335: stepName = "model.Holes.AddThroughAll"
12336: hole26 = model.Holes.AddThroughAll(profile22, 1, holedata25)
12337: stepName = "helpers.CheckFeature"
12338: CheckFeature(doc, hole26, volume27, "change", "model.Holes.AddThroughAll", False)
            Case "D05a"
            Case "D06a"
12341: stepName = "helpers.BasePlane"
12342: plane1 = BasePlane(doc, "XY")
12343: stepName = "doc.ProfileSets.Add"
12344: ps2 = doc.ProfileSets.Add()
12345: stepName = "ps2.Profiles.Add"
12346: profile3 = ps2.Profiles.Add(plane1)
12347: stepName = "profile3.Lines2d.AddBy2Points"
12348: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
12349: stepName = "profile3.Dimensions.Constraint"
12350: profile3.Dimensions.Constraint = False
12351: stepName = "profile3.Dimensions.AddLength"
12352: dimension5 = profile3.Dimensions.AddLength(line4)
12353: stepName = "profile3.Lines2d.AddBy2Points"
12354: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.02, 0.0, 0), Coordinate(profile3, 0.06, 0.02, 0.0, 1))
12355: stepName = "profile3.Dimensions.Constraint"
12356: profile3.Dimensions.Constraint = False
12357: stepName = "profile3.Dimensions.AddLength"
12358: dimension7 = profile3.Dimensions.AddLength(line6)
12359: stepName = "profile3.Lines2d.AddBy2Points"
12360: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.02, 0.0, 0), Coordinate(profile3, 0.06, 0.02, 0.0, 1), Coordinate(profile3, 0.04, 0.04, 0.0, 0), Coordinate(profile3, 0.04, 0.04, 0.0, 1))
12361: stepName = "profile3.Dimensions.Constraint"
12362: profile3.Dimensions.Constraint = False
12363: stepName = "profile3.Dimensions.AddLength"
12364: dimension9 = profile3.Dimensions.AddLength(line8)
12365: stepName = "profile3.Lines2d.AddBy2Points"
12366: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.04, 0.0, 0), Coordinate(profile3, 0.04, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
12367: stepName = "profile3.Dimensions.Constraint"
12368: profile3.Dimensions.Constraint = False
12369: stepName = "profile3.Dimensions.AddLength"
12370: dimension11 = profile3.Dimensions.AddLength(line10)
12371: stepName = "profile3.Lines2d.AddBy2Points"
12372: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
12373: stepName = "profile3.Dimensions.Constraint"
12374: profile3.Dimensions.Constraint = False
12375: stepName = "profile3.Dimensions.AddLength"
12376: dimension13 = profile3.Dimensions.AddLength(line12)
12377: stepName = "profile3.Relations2d.AddKeypoint"
12378: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
12379: stepName = "profile3.Relations2d.AddKeypoint"
12380: profile3.Relations2d.AddKeypoint(line6, 1, line8, 0)
12381: stepName = "profile3.Relations2d.AddKeypoint"
12382: profile3.Relations2d.AddKeypoint(line8, 1, line10, 0)
12383: stepName = "profile3.Relations2d.AddKeypoint"
12384: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
12385: stepName = "profile3.Relations2d.AddFix"
12386: profile3.Relations2d.AddFix(line4)
12387: stepName = "profile3.End"
12388: validation14 = profile3.[End](12)
12389: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
12390: stepName = "profile3.Visible"
12391: profile3.Visible = False
12392: stepName = "helpers.BodyVolume"
12393: volume15 = BodyVolume(doc)
12394: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12395: array218 = TypedArray("Profile", New Object() {profile3})
12396: model = doc.Models.AddFiniteExtrudedProtrusion(1, array218, PlaneSide(plane1, 2, 2), 0.01)
12397: stepName = "helpers.CheckFeature"
12398: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12399: stepName = "model.ExtrudedProtrusions.Item"
12400: feature16 = model.ExtrudedProtrusions.Item(1)
12401: stepName = "helpers.FaceAt"
12402: face17 = FaceAt(model, 0.02, 0.02, 0.01, 0, 0, 1)
12403: stepName = "doc.RefPlanes.AddParallelByDistance"
12404: plane18 = doc.RefPlanes.AddParallelByDistance(face17, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12405: stepName = "doc.ProfileSets.Add"
12406: ps19 = doc.ProfileSets.Add()
12407: stepName = "ps19.Profiles.Add"
12408: profile20 = ps19.Profiles.Add(plane18)
12409: stepName = "profile20.Holes2d.Add"
12410: point21 = profile20.Holes2d.Add(Coordinate(profile20, 0.02, 0.02, 0.01, 0), Coordinate(profile20, 0.02, 0.02, 0.01, 1))
12411: stepName = "profile20.End"
12412: validation22 = profile20.[End](1)
12413: If CInt(validation22) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation22))
12414: stepName = "profile20.Visible"
12415: profile20.Visible = False
12416: stepName = "doc.HoleDataCollection.Add"
12417: holedata23 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.01, 0.0, 0.0, 0.0, 0.0, 0)
12418: stepName = "helpers.BodyVolume"
12419: volume25 = BodyVolume(doc)
12420: stepName = "model.Holes.AddThroughAll"
12421: hole24 = model.Holes.AddThroughAll(profile20, 1, holedata23)
12422: stepName = "helpers.CheckFeature"
12423: CheckFeature(doc, hole24, volume25, "change", "model.Holes.AddThroughAll", False)
            Case "D08a"
            Case "D08b"
            Case "D09a"
            Case "D09b"
            Case "F10a-block"
12429: stepName = "helpers.BasePlane"
12430: plane1 = BasePlane(doc, "XY")
12431: stepName = "doc.ProfileSets.Add"
12432: ps2 = doc.ProfileSets.Add()
12433: stepName = "ps2.Profiles.Add"
12434: profile3 = ps2.Profiles.Add(plane1)
12435: stepName = "profile3.Lines2d.AddBy2Points"
12436: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
12437: stepName = "profile3.Lines2d.AddBy2Points"
12438: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
12439: stepName = "profile3.Lines2d.AddBy2Points"
12440: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12441: stepName = "profile3.Lines2d.AddBy2Points"
12442: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12443: stepName = "profile3.Relations2d.AddKeypoint"
12444: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12445: stepName = "profile3.Relations2d.AddKeypoint"
12446: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12447: stepName = "profile3.Relations2d.AddKeypoint"
12448: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12449: stepName = "profile3.Relations2d.AddKeypoint"
12450: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12451: stepName = "profile3.Relations2d.AddFix"
12452: profile3.Relations2d.AddFix(line4)
12453: stepName = "profile3.Relations2d.AddFix"
12454: profile3.Relations2d.AddFix(line6)
12455: stepName = "profile3.Dimensions.Constraint"
12456: profile3.Dimensions.Constraint = False
12457: stepName = "profile3.Dimensions.AddLength"
12458: dimension8 = profile3.Dimensions.AddLength(line4)
12459: stepName = "profile3.Dimensions.AddLength"
12460: dimension9 = profile3.Dimensions.AddLength(line5)
12461: stepName = "profile3.End"
12462: validation10 = profile3.[End](12)
12463: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12464: stepName = "profile3.Visible"
12465: profile3.Visible = False
12466: stepName = "helpers.BodyVolume"
12467: volume11 = BodyVolume(doc)
12468: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12469: array219 = TypedArray("Profile", New Object() {profile3})
12470: model = doc.Models.AddFiniteExtrudedProtrusion(1, array219, PlaneSide(plane1, 2, 2), 0.01)
12471: stepName = "helpers.CheckFeature"
12472: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12473: stepName = "model.ExtrudedProtrusions.Item"
12474: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10a-pin"
12476: stepName = "helpers.BasePlane"
12477: plane1 = BasePlane(doc, "XY")
12478: stepName = "doc.ProfileSets.Add"
12479: ps2 = doc.ProfileSets.Add()
12480: stepName = "ps2.Profiles.Add"
12481: profile3 = ps2.Profiles.Add(plane1)
12482: stepName = "profile3.Circles2d.AddByCenterRadius"
12483: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
12484: stepName = "profile3.Relations2d.AddFix"
12485: profile3.Relations2d.AddFix(circle4)
12486: stepName = "profile3.Dimensions.Constraint"
12487: profile3.Dimensions.Constraint = False
12488: stepName = "profile3.Dimensions.AddCircularDiameter"
12489: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12490: stepName = "profile3.End"
12491: validation6 = profile3.[End](12)
12492: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
12493: stepName = "profile3.Visible"
12494: profile3.Visible = False
12495: stepName = "helpers.BodyVolume"
12496: volume7 = BodyVolume(doc)
12497: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12498: array220 = TypedArray("Profile", New Object() {profile3})
12499: model = doc.Models.AddFiniteExtrudedProtrusion(1, array220, PlaneSide(plane1, 2, 2), 0.02)
12500: stepName = "helpers.CheckFeature"
12501: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12502: stepName = "model.ExtrudedProtrusions.Item"
12503: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10b-block"
12505: stepName = "helpers.BasePlane"
12506: plane1 = BasePlane(doc, "XY")
12507: stepName = "doc.ProfileSets.Add"
12508: ps2 = doc.ProfileSets.Add()
12509: stepName = "ps2.Profiles.Add"
12510: profile3 = ps2.Profiles.Add(plane1)
12511: stepName = "profile3.Lines2d.AddBy2Points"
12512: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
12513: stepName = "profile3.Lines2d.AddBy2Points"
12514: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
12515: stepName = "profile3.Lines2d.AddBy2Points"
12516: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12517: stepName = "profile3.Lines2d.AddBy2Points"
12518: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12519: stepName = "profile3.Relations2d.AddKeypoint"
12520: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12521: stepName = "profile3.Relations2d.AddKeypoint"
12522: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12523: stepName = "profile3.Relations2d.AddKeypoint"
12524: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12525: stepName = "profile3.Relations2d.AddKeypoint"
12526: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12527: stepName = "profile3.Relations2d.AddFix"
12528: profile3.Relations2d.AddFix(line4)
12529: stepName = "profile3.Relations2d.AddFix"
12530: profile3.Relations2d.AddFix(line6)
12531: stepName = "profile3.Dimensions.Constraint"
12532: profile3.Dimensions.Constraint = False
12533: stepName = "profile3.Dimensions.AddLength"
12534: dimension8 = profile3.Dimensions.AddLength(line4)
12535: stepName = "profile3.Dimensions.AddLength"
12536: dimension9 = profile3.Dimensions.AddLength(line5)
12537: stepName = "profile3.End"
12538: validation10 = profile3.[End](12)
12539: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12540: stepName = "profile3.Visible"
12541: profile3.Visible = False
12542: stepName = "helpers.BodyVolume"
12543: volume11 = BodyVolume(doc)
12544: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12545: array221 = TypedArray("Profile", New Object() {profile3})
12546: model = doc.Models.AddFiniteExtrudedProtrusion(1, array221, PlaneSide(plane1, 2, 2), 0.01)
12547: stepName = "helpers.CheckFeature"
12548: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12549: stepName = "model.ExtrudedProtrusions.Item"
12550: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10b-pin"
12552: stepName = "helpers.BasePlane"
12553: plane1 = BasePlane(doc, "XY")
12554: stepName = "doc.ProfileSets.Add"
12555: ps2 = doc.ProfileSets.Add()
12556: stepName = "ps2.Profiles.Add"
12557: profile3 = ps2.Profiles.Add(plane1)
12558: stepName = "profile3.Circles2d.AddByCenterRadius"
12559: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
12560: stepName = "profile3.Relations2d.AddFix"
12561: profile3.Relations2d.AddFix(circle4)
12562: stepName = "profile3.Dimensions.Constraint"
12563: profile3.Dimensions.Constraint = False
12564: stepName = "profile3.Dimensions.AddCircularDiameter"
12565: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12566: stepName = "profile3.End"
12567: validation6 = profile3.[End](12)
12568: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
12569: stepName = "profile3.Visible"
12570: profile3.Visible = False
12571: stepName = "helpers.BodyVolume"
12572: volume7 = BodyVolume(doc)
12573: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12574: array222 = TypedArray("Profile", New Object() {profile3})
12575: model = doc.Models.AddFiniteExtrudedProtrusion(1, array222, PlaneSide(plane1, 2, 2), 0.02)
12576: stepName = "helpers.CheckFeature"
12577: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12578: stepName = "model.ExtrudedProtrusions.Item"
12579: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10c-block"
12581: stepName = "helpers.BasePlane"
12582: plane1 = BasePlane(doc, "XY")
12583: stepName = "doc.ProfileSets.Add"
12584: ps2 = doc.ProfileSets.Add()
12585: stepName = "ps2.Profiles.Add"
12586: profile3 = ps2.Profiles.Add(plane1)
12587: stepName = "profile3.Lines2d.AddBy2Points"
12588: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
12589: stepName = "profile3.Lines2d.AddBy2Points"
12590: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
12591: stepName = "profile3.Lines2d.AddBy2Points"
12592: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12593: stepName = "profile3.Lines2d.AddBy2Points"
12594: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12595: stepName = "profile3.Relations2d.AddKeypoint"
12596: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12597: stepName = "profile3.Relations2d.AddKeypoint"
12598: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12599: stepName = "profile3.Relations2d.AddKeypoint"
12600: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12601: stepName = "profile3.Relations2d.AddKeypoint"
12602: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12603: stepName = "profile3.Relations2d.AddFix"
12604: profile3.Relations2d.AddFix(line4)
12605: stepName = "profile3.Relations2d.AddFix"
12606: profile3.Relations2d.AddFix(line6)
12607: stepName = "profile3.Dimensions.Constraint"
12608: profile3.Dimensions.Constraint = False
12609: stepName = "profile3.Dimensions.AddLength"
12610: dimension8 = profile3.Dimensions.AddLength(line4)
12611: stepName = "profile3.Dimensions.AddLength"
12612: dimension9 = profile3.Dimensions.AddLength(line5)
12613: stepName = "profile3.End"
12614: validation10 = profile3.[End](12)
12615: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12616: stepName = "profile3.Visible"
12617: profile3.Visible = False
12618: stepName = "helpers.BodyVolume"
12619: volume11 = BodyVolume(doc)
12620: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12621: array223 = TypedArray("Profile", New Object() {profile3})
12622: model = doc.Models.AddFiniteExtrudedProtrusion(1, array223, PlaneSide(plane1, 2, 2), 0.01)
12623: stepName = "helpers.CheckFeature"
12624: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12625: stepName = "model.ExtrudedProtrusions.Item"
12626: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10c-pin"
12628: stepName = "helpers.BasePlane"
12629: plane1 = BasePlane(doc, "XY")
12630: stepName = "doc.ProfileSets.Add"
12631: ps2 = doc.ProfileSets.Add()
12632: stepName = "ps2.Profiles.Add"
12633: profile3 = ps2.Profiles.Add(plane1)
12634: stepName = "profile3.Circles2d.AddByCenterRadius"
12635: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
12636: stepName = "profile3.Relations2d.AddFix"
12637: profile3.Relations2d.AddFix(circle4)
12638: stepName = "profile3.Dimensions.Constraint"
12639: profile3.Dimensions.Constraint = False
12640: stepName = "profile3.Dimensions.AddCircularDiameter"
12641: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12642: stepName = "profile3.End"
12643: validation6 = profile3.[End](12)
12644: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
12645: stepName = "profile3.Visible"
12646: profile3.Visible = False
12647: stepName = "helpers.BodyVolume"
12648: volume7 = BodyVolume(doc)
12649: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12650: array224 = TypedArray("Profile", New Object() {profile3})
12651: model = doc.Models.AddFiniteExtrudedProtrusion(1, array224, PlaneSide(plane1, 2, 2), 0.02)
12652: stepName = "helpers.CheckFeature"
12653: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12654: stepName = "model.ExtrudedProtrusions.Item"
12655: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10d-block"
12657: stepName = "helpers.BasePlane"
12658: plane1 = BasePlane(doc, "XY")
12659: stepName = "doc.ProfileSets.Add"
12660: ps2 = doc.ProfileSets.Add()
12661: stepName = "ps2.Profiles.Add"
12662: profile3 = ps2.Profiles.Add(plane1)
12663: stepName = "profile3.Lines2d.AddBy2Points"
12664: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
12665: stepName = "profile3.Lines2d.AddBy2Points"
12666: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
12667: stepName = "profile3.Lines2d.AddBy2Points"
12668: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12669: stepName = "profile3.Lines2d.AddBy2Points"
12670: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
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
12697: array225 = TypedArray("Profile", New Object() {profile3})
12698: model = doc.Models.AddFiniteExtrudedProtrusion(1, array225, PlaneSide(plane1, 2, 2), 0.01)
12699: stepName = "helpers.CheckFeature"
12700: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12701: stepName = "model.ExtrudedProtrusions.Item"
12702: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10d-pin"
12704: stepName = "helpers.BasePlane"
12705: plane1 = BasePlane(doc, "XY")
12706: stepName = "doc.ProfileSets.Add"
12707: ps2 = doc.ProfileSets.Add()
12708: stepName = "ps2.Profiles.Add"
12709: profile3 = ps2.Profiles.Add(plane1)
12710: stepName = "profile3.Circles2d.AddByCenterRadius"
12711: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
12712: stepName = "profile3.Relations2d.AddFix"
12713: profile3.Relations2d.AddFix(circle4)
12714: stepName = "profile3.Dimensions.Constraint"
12715: profile3.Dimensions.Constraint = False
12716: stepName = "profile3.Dimensions.AddCircularDiameter"
12717: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12718: stepName = "profile3.End"
12719: validation6 = profile3.[End](12)
12720: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
12721: stepName = "profile3.Visible"
12722: profile3.Visible = False
12723: stepName = "helpers.BodyVolume"
12724: volume7 = BodyVolume(doc)
12725: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12726: array226 = TypedArray("Profile", New Object() {profile3})
12727: model = doc.Models.AddFiniteExtrudedProtrusion(1, array226, PlaneSide(plane1, 2, 2), 0.02)
12728: stepName = "helpers.CheckFeature"
12729: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12730: stepName = "model.ExtrudedProtrusions.Item"
12731: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10e-block"
12733: stepName = "helpers.BasePlane"
12734: plane1 = BasePlane(doc, "XY")
12735: stepName = "doc.ProfileSets.Add"
12736: ps2 = doc.ProfileSets.Add()
12737: stepName = "ps2.Profiles.Add"
12738: profile3 = ps2.Profiles.Add(plane1)
12739: stepName = "profile3.Lines2d.AddBy2Points"
12740: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
12741: stepName = "profile3.Lines2d.AddBy2Points"
12742: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
12743: stepName = "profile3.Lines2d.AddBy2Points"
12744: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12745: stepName = "profile3.Lines2d.AddBy2Points"
12746: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12747: stepName = "profile3.Relations2d.AddKeypoint"
12748: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12749: stepName = "profile3.Relations2d.AddKeypoint"
12750: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12751: stepName = "profile3.Relations2d.AddKeypoint"
12752: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12753: stepName = "profile3.Relations2d.AddKeypoint"
12754: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12755: stepName = "profile3.Relations2d.AddFix"
12756: profile3.Relations2d.AddFix(line4)
12757: stepName = "profile3.Relations2d.AddFix"
12758: profile3.Relations2d.AddFix(line6)
12759: stepName = "profile3.Dimensions.Constraint"
12760: profile3.Dimensions.Constraint = False
12761: stepName = "profile3.Dimensions.AddLength"
12762: dimension8 = profile3.Dimensions.AddLength(line4)
12763: stepName = "profile3.Dimensions.AddLength"
12764: dimension9 = profile3.Dimensions.AddLength(line5)
12765: stepName = "profile3.End"
12766: validation10 = profile3.[End](12)
12767: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12768: stepName = "profile3.Visible"
12769: profile3.Visible = False
12770: stepName = "helpers.BodyVolume"
12771: volume11 = BodyVolume(doc)
12772: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12773: array227 = TypedArray("Profile", New Object() {profile3})
12774: model = doc.Models.AddFiniteExtrudedProtrusion(1, array227, PlaneSide(plane1, 2, 2), 0.01)
12775: stepName = "helpers.CheckFeature"
12776: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12777: stepName = "model.ExtrudedProtrusions.Item"
12778: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10e-pin"
12780: stepName = "helpers.BasePlane"
12781: plane1 = BasePlane(doc, "XY")
12782: stepName = "doc.ProfileSets.Add"
12783: ps2 = doc.ProfileSets.Add()
12784: stepName = "ps2.Profiles.Add"
12785: profile3 = ps2.Profiles.Add(plane1)
12786: stepName = "profile3.Circles2d.AddByCenterRadius"
12787: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
12788: stepName = "profile3.Relations2d.AddFix"
12789: profile3.Relations2d.AddFix(circle4)
12790: stepName = "profile3.Dimensions.Constraint"
12791: profile3.Dimensions.Constraint = False
12792: stepName = "profile3.Dimensions.AddCircularDiameter"
12793: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12794: stepName = "profile3.End"
12795: validation6 = profile3.[End](12)
12796: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
12797: stepName = "profile3.Visible"
12798: profile3.Visible = False
12799: stepName = "helpers.BodyVolume"
12800: volume7 = BodyVolume(doc)
12801: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12802: array228 = TypedArray("Profile", New Object() {profile3})
12803: model = doc.Models.AddFiniteExtrudedProtrusion(1, array228, PlaneSide(plane1, 2, 2), 0.02)
12804: stepName = "helpers.CheckFeature"
12805: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12806: stepName = "model.ExtrudedProtrusions.Item"
12807: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10f-block"
12809: stepName = "helpers.BasePlane"
12810: plane1 = BasePlane(doc, "XY")
12811: stepName = "doc.ProfileSets.Add"
12812: ps2 = doc.ProfileSets.Add()
12813: stepName = "ps2.Profiles.Add"
12814: profile3 = ps2.Profiles.Add(plane1)
12815: stepName = "profile3.Lines2d.AddBy2Points"
12816: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
12817: stepName = "profile3.Lines2d.AddBy2Points"
12818: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
12819: stepName = "profile3.Lines2d.AddBy2Points"
12820: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12821: stepName = "profile3.Lines2d.AddBy2Points"
12822: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12823: stepName = "profile3.Relations2d.AddKeypoint"
12824: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12825: stepName = "profile3.Relations2d.AddKeypoint"
12826: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12827: stepName = "profile3.Relations2d.AddKeypoint"
12828: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12829: stepName = "profile3.Relations2d.AddKeypoint"
12830: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12831: stepName = "profile3.Relations2d.AddFix"
12832: profile3.Relations2d.AddFix(line4)
12833: stepName = "profile3.Relations2d.AddFix"
12834: profile3.Relations2d.AddFix(line6)
12835: stepName = "profile3.Dimensions.Constraint"
12836: profile3.Dimensions.Constraint = False
12837: stepName = "profile3.Dimensions.AddLength"
12838: dimension8 = profile3.Dimensions.AddLength(line4)
12839: stepName = "profile3.Dimensions.AddLength"
12840: dimension9 = profile3.Dimensions.AddLength(line5)
12841: stepName = "profile3.End"
12842: validation10 = profile3.[End](12)
12843: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12844: stepName = "profile3.Visible"
12845: profile3.Visible = False
12846: stepName = "helpers.BodyVolume"
12847: volume11 = BodyVolume(doc)
12848: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12849: array229 = TypedArray("Profile", New Object() {profile3})
12850: model = doc.Models.AddFiniteExtrudedProtrusion(1, array229, PlaneSide(plane1, 2, 2), 0.01)
12851: stepName = "helpers.CheckFeature"
12852: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12853: stepName = "model.ExtrudedProtrusions.Item"
12854: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10f-pin"
12856: stepName = "helpers.BasePlane"
12857: plane1 = BasePlane(doc, "XY")
12858: stepName = "doc.ProfileSets.Add"
12859: ps2 = doc.ProfileSets.Add()
12860: stepName = "ps2.Profiles.Add"
12861: profile3 = ps2.Profiles.Add(plane1)
12862: stepName = "profile3.Circles2d.AddByCenterRadius"
12863: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
12864: stepName = "profile3.Relations2d.AddFix"
12865: profile3.Relations2d.AddFix(circle4)
12866: stepName = "profile3.Dimensions.Constraint"
12867: profile3.Dimensions.Constraint = False
12868: stepName = "profile3.Dimensions.AddCircularDiameter"
12869: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12870: stepName = "profile3.End"
12871: validation6 = profile3.[End](12)
12872: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
12873: stepName = "profile3.Visible"
12874: profile3.Visible = False
12875: stepName = "helpers.BodyVolume"
12876: volume7 = BodyVolume(doc)
12877: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12878: array230 = TypedArray("Profile", New Object() {profile3})
12879: model = doc.Models.AddFiniteExtrudedProtrusion(1, array230, PlaneSide(plane1, 2, 2), 0.02)
12880: stepName = "helpers.CheckFeature"
12881: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12882: stepName = "model.ExtrudedProtrusions.Item"
12883: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "F10g-block"
12885: stepName = "helpers.BasePlane"
12886: plane1 = BasePlane(doc, "XY")
12887: stepName = "doc.ProfileSets.Add"
12888: ps2 = doc.ProfileSets.Add()
12889: stepName = "ps2.Profiles.Add"
12890: profile3 = ps2.Profiles.Add(plane1)
12891: stepName = "profile3.Lines2d.AddBy2Points"
12892: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
12893: stepName = "profile3.Lines2d.AddBy2Points"
12894: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
12895: stepName = "profile3.Lines2d.AddBy2Points"
12896: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12897: stepName = "profile3.Lines2d.AddBy2Points"
12898: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12899: stepName = "profile3.Relations2d.AddKeypoint"
12900: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12901: stepName = "profile3.Relations2d.AddKeypoint"
12902: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12903: stepName = "profile3.Relations2d.AddKeypoint"
12904: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12905: stepName = "profile3.Relations2d.AddKeypoint"
12906: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12907: stepName = "profile3.Relations2d.AddFix"
12908: profile3.Relations2d.AddFix(line4)
12909: stepName = "profile3.Relations2d.AddFix"
12910: profile3.Relations2d.AddFix(line6)
12911: stepName = "profile3.Dimensions.Constraint"
12912: profile3.Dimensions.Constraint = False
12913: stepName = "profile3.Dimensions.AddLength"
12914: dimension8 = profile3.Dimensions.AddLength(line4)
12915: stepName = "profile3.Dimensions.AddLength"
12916: dimension9 = profile3.Dimensions.AddLength(line5)
12917: stepName = "profile3.End"
12918: validation10 = profile3.[End](12)
12919: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12920: stepName = "profile3.Visible"
12921: profile3.Visible = False
12922: stepName = "helpers.BodyVolume"
12923: volume11 = BodyVolume(doc)
12924: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12925: array231 = TypedArray("Profile", New Object() {profile3})
12926: model = doc.Models.AddFiniteExtrudedProtrusion(1, array231, PlaneSide(plane1, 2, 2), 0.01)
12927: stepName = "helpers.CheckFeature"
12928: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12929: stepName = "model.ExtrudedProtrusions.Item"
12930: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10g-pin"
12932: stepName = "helpers.BasePlane"
12933: plane1 = BasePlane(doc, "XY")
12934: stepName = "doc.ProfileSets.Add"
12935: ps2 = doc.ProfileSets.Add()
12936: stepName = "ps2.Profiles.Add"
12937: profile3 = ps2.Profiles.Add(plane1)
12938: stepName = "profile3.Circles2d.AddByCenterRadius"
12939: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
12940: stepName = "profile3.Relations2d.AddFix"
12941: profile3.Relations2d.AddFix(circle4)
12942: stepName = "profile3.Dimensions.Constraint"
12943: profile3.Dimensions.Constraint = False
12944: stepName = "profile3.Dimensions.AddCircularDiameter"
12945: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12946: stepName = "profile3.End"
12947: validation6 = profile3.[End](12)
12948: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
12949: stepName = "profile3.Visible"
12950: profile3.Visible = False
12951: stepName = "helpers.BodyVolume"
12952: volume7 = BodyVolume(doc)
12953: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12954: array232 = TypedArray("Profile", New Object() {profile3})
12955: model = doc.Models.AddFiniteExtrudedProtrusion(1, array232, PlaneSide(plane1, 2, 2), 0.02)
12956: stepName = "helpers.CheckFeature"
12957: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12958: stepName = "model.ExtrudedProtrusions.Item"
12959: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "D09a-D09-part"
12961: stepName = "helpers.BasePlane"
12962: plane1 = BasePlane(doc, "XY")
12963: stepName = "doc.ProfileSets.Add"
12964: ps2 = doc.ProfileSets.Add()
12965: stepName = "ps2.Profiles.Add"
12966: profile3 = ps2.Profiles.Add(plane1)
12967: stepName = "profile3.Lines2d.AddBy2Points"
12968: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
12969: stepName = "profile3.Lines2d.AddBy2Points"
12970: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
12971: stepName = "profile3.Lines2d.AddBy2Points"
12972: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12973: stepName = "profile3.Lines2d.AddBy2Points"
12974: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12975: stepName = "profile3.Relations2d.AddKeypoint"
12976: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12977: stepName = "profile3.Relations2d.AddKeypoint"
12978: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12979: stepName = "profile3.Relations2d.AddKeypoint"
12980: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12981: stepName = "profile3.Relations2d.AddKeypoint"
12982: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12983: stepName = "profile3.Relations2d.AddFix"
12984: profile3.Relations2d.AddFix(line4)
12985: stepName = "profile3.Relations2d.AddFix"
12986: profile3.Relations2d.AddFix(line6)
12987: stepName = "profile3.Dimensions.Constraint"
12988: profile3.Dimensions.Constraint = False
12989: stepName = "profile3.Dimensions.AddLength"
12990: dimension8 = profile3.Dimensions.AddLength(line4)
12991: stepName = "profile3.Dimensions.AddLength"
12992: dimension9 = profile3.Dimensions.AddLength(line5)
12993: stepName = "profile3.End"
12994: validation10 = profile3.[End](12)
12995: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12996: stepName = "profile3.Visible"
12997: profile3.Visible = False
12998: stepName = "helpers.BodyVolume"
12999: volume11 = BodyVolume(doc)
13000: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13001: array233 = TypedArray("Profile", New Object() {profile3})
13002: model = doc.Models.AddFiniteExtrudedProtrusion(1, array233, PlaneSide(plane1, 2, 2), 0.01)
13003: stepName = "helpers.CheckFeature"
13004: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13005: stepName = "model.ExtrudedProtrusions.Item"
13006: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "D09b-D09-part"
13008: stepName = "helpers.BasePlane"
13009: plane1 = BasePlane(doc, "XY")
13010: stepName = "doc.ProfileSets.Add"
13011: ps2 = doc.ProfileSets.Add()
13012: stepName = "ps2.Profiles.Add"
13013: profile3 = ps2.Profiles.Add(plane1)
13014: stepName = "profile3.Lines2d.AddBy2Points"
13015: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
13016: stepName = "profile3.Lines2d.AddBy2Points"
13017: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
13018: stepName = "profile3.Lines2d.AddBy2Points"
13019: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
13020: stepName = "profile3.Lines2d.AddBy2Points"
13021: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
13022: stepName = "profile3.Relations2d.AddKeypoint"
13023: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
13024: stepName = "profile3.Relations2d.AddKeypoint"
13025: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
13026: stepName = "profile3.Relations2d.AddKeypoint"
13027: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
13028: stepName = "profile3.Relations2d.AddKeypoint"
13029: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
13030: stepName = "profile3.Relations2d.AddFix"
13031: profile3.Relations2d.AddFix(line4)
13032: stepName = "profile3.Relations2d.AddFix"
13033: profile3.Relations2d.AddFix(line6)
13034: stepName = "profile3.Dimensions.Constraint"
13035: profile3.Dimensions.Constraint = False
13036: stepName = "profile3.Dimensions.AddLength"
13037: dimension8 = profile3.Dimensions.AddLength(line4)
13038: stepName = "profile3.Dimensions.AddLength"
13039: dimension9 = profile3.Dimensions.AddLength(line5)
13040: stepName = "profile3.End"
13041: validation10 = profile3.[End](12)
13042: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
13043: stepName = "profile3.Visible"
13044: profile3.Visible = False
13045: stepName = "helpers.BodyVolume"
13046: volume11 = BodyVolume(doc)
13047: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
13048: array234 = TypedArray("Profile", New Object() {profile3})
13049: model = doc.Models.AddFiniteExtrudedProtrusion(1, array234, PlaneSide(plane1, 2, 2), 0.01)
13050: stepName = "helpers.CheckFeature"
13051: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
13052: stepName = "model.ExtrudedProtrusions.Item"
13053: feature12 = model.ExtrudedProtrusions.Item(1)
            Case Else
13055: Throw New Exception("No emitted design: " & id)
        End Select
        Catch ex As Exception
13058: If flangeDiagnosticText <> "" Then LogMessage(id & ": " & flangeDiagnosticText)
13059: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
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
13070: Return ConvertLibrary(DirectCast(library, System.Runtime.InteropServices.ComTypes.ITypeLib))
    End Function
    Public Shared Function ConvertLibrary(ByVal library As System.Runtime.InteropServices.ComTypes.ITypeLib) As System.Reflection.Assembly
13073: Dim name As String = System.Runtime.InteropServices.Marshal.GetTypeLibName(library)
13074: If Cache.ContainsKey(name) Then Return Cache(name)
13075: Dim converter As New System.Runtime.InteropServices.TypeLibConverter()
13076: Dim result As System.Reflection.Assembly = converter.ConvertTypeLibToAssembly(library, "Interop." & name & ".dll", System.Runtime.InteropServices.TypeLibImporterFlags.None, New InteropSink(), Nothing, Nothing, "Interop." & name, Nothing)
        Cache.Add(name, result)
13078: Return result
    End Function
End Class

'@
Add-Type -TypeDefinition $source -Language VisualBasic -ReferencedAssemblies 'System.dll','System.Core.dll','Microsoft.VisualBasic.dll','System.Web.Extensions.dll'
$designs = @'
[{"id":"P01a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P01b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":7200,"bbox":[[-10,-15,0],[10,15,12]]}},{"id":"P02a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":62831.85,"bbox":[[-30,-30,0],[30,30,40]]}},{"id":"P02b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":47123.89,"bbox":[[null,null,0],[null,null,40]],"hints":[{"bbox":[[null,null,-40],[null,null,0]],"text":"It sits below the XY plane (upside down). Fig. 2 shows how to keep it above."}]}},{"id":"P03a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5803.65,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P03b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5671.7,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P04a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5991.42,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P04b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5980.69,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P04c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5982.83,"bbox":[[-10,-15,0],[10,15,10]],"hints":[{"volume":5961.36,"text":"Both edges look like R3, so it was probably made from P04b. Open P04a (R2), add the second edge to the same fillet, and Save As P04c."}]}},{"id":"P04d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":null,"bbox":[[-10,-15,0],[10,15,10]],"manual":"How the radius changes between the two ends is up to the app, so we compare the volume by hand (about 5990.7 mm\u00b3 if the radius grows evenly from R1 at the bottom to R3 at the top)."}},{"id":"P04e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":null,"bbox":[[-10,-15,0],[10,15,10]],"manual":"By symmetry, the evenly varying fillet has the same volume as P04d (about 5990.7 mm\u00b3), so we compare the volume by hand."}},{"id":"P05a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5990,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P05b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5977.5,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P05c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5980,"bbox":[[-10,-15,0],[10,15,10]],"hints":[{"volume":5960,"text":"Both distances look like 2. Distance 1 is 1, Distance 2 is 2."}]}},{"id":"P05d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5980,"bbox":[[-10,-15,0],[10,15,10]],"manual":"Flip swaps the 1 and the 2 between the faces, so its numbers match your P05c on purpose; we check by hand that the 2 is on the other face. P05d must not be the same as P05c.","hints":[{"volume":5960,"text":"Both distances look like 2. Distance 1 is 1, Distance 2 is 2."}]}},{"id":"P05e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5976.91,"bbox":[[-10,-15,0],[10,15,10]],"hints":[{"volume":5930.72,"text":"The cut is 2 \u00d7 3.46, not 2 \u00d7 1.15: the angle looks like 60\u00b0, or it was measured from the other face. Check the Angle is 30; if it is, write on the card that the app measured it from the other face."},{"volume":5960,"text":"Both sides of the cut look like 2: the angle may still be 45\u00b0. Set the Angle to 30."}]}},{"id":"P05f","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5976.91,"bbox":[[-10,-15,0],[10,15,10]],"manual":"Flip moves the 2 to the other face, so its numbers match your P05e on purpose; we check by hand that the 2 runs along the other face. P05f must not be the same as P05e.","hints":[{"volume":5930.72,"text":"The cut is 2 \u00d7 3.46, not 2 \u00d7 1.15: the angle looks like 60\u00b0, or it was measured from the other face. Check the Angle is 30; if it is, write on the card that the app measured it from the other face."},{"volume":5960,"text":"Both sides of the cut look like 2: the angle may still be 45\u00b0. Set the Angle to 30."}]}},{"id":"P06a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":2098.5,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P06b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":2672,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P07a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":11623.01,"bbox":[[0,0,0],[60,40,5]]}},{"id":"P07b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":11497.35,"bbox":[[0,0,0],[60,40,5]]}},{"id":"P08a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":13288.94,"bbox":[[-30,-30,0],[30,30,5]]}},{"id":"P08b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":13006.19,"bbox":[[-30,-30,0],[30,30,5]]}},{"id":"P09a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6250,"bbox":[[-10,-20,0],[10,20,10]]}},{"id":"P09b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6300,"bbox":[[-10,-20,0],[10,20,10]]}},{"id":"P10a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":825.71}},{"id":"P10b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":1290.17}},{"id":"P11a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"bbox":[[-10,-10,0],[10,10,30]]}},{"id":"P11b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"bbox":[[-10,-10,0],[10,10,40]]}},{"id":"P12a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"size":[20,30,10]}},{"id":"P12b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":9375,"size":[25,30,12.5]}},{"id":"P13a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":392.7,"bbox":[[-5,-5,15],[5,5,20]]}},{"id":"P13b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":392.7,"bbox":[[-5,-5,20],[5,5,25]]}},{"id":"P14a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":299.43}},{"id":"P14b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":318.09}},{"id":"P15a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P15b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P16a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":392.7,"size":[5,5,20]}},{"id":"S01a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":12000,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S01b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2.5,"bend_radius":1,"k_factor":0.44},"volume":15000,"bbox":[[0,0,0],[100,60,2.5]]}},{"id":"S02a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32,"bbox":[[0,0,0],[100,null,20]]}},{"id":"S02b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":16428.32,"bbox":[[0,0,0],[100,null,25]]}},{"id":"S02c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"The volume depends on the option you picked; we compare it by hand."}},{"id":"S02d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"The volume depends on the option you picked; we compare it by hand."}},{"id":"S02e","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"The volume depends on the option you picked; we compare it by hand."}},{"id":"S02f","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[100,null,20]],"manual":"A part-width flange adds bend reliefs at its ends; we compare it by hand."}},{"id":"S02g","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[100,null,20]],"manual":"A part-width flange adds bend reliefs at its ends; we compare it by hand."}},{"id":"S02h","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32,"bbox":[[0,0,0],[100,null,20]],"manual":"The relief depth doesn't change this part's shape, so we check the setting in the file by hand."}},{"id":"S02i","scripted":false,"why_not":"Installed ordered Solid Edge 2026 has no bend-transition choice for a flange: probed on a real install (2026-11-22) the members of Flange (50), MultiEdgeFlange (59) and ContourFlange (64), the 26 arguments of MultiEdgeFlanges.Add and Flanges.Add, and the 26 sheet-metal rules of the document; none selects how the bends of a flange meet (the only member with Transition in its name on the sheet-metal document switches the solution manager), and a COM setter probe of a BendTransition member was rejected","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"We check the bend transition by hand."}},{"id":"S03a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03e","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03f","scripted":false,"why_not":"Probed 2026 CE full-width/default round bend relief with the specified circular corner relief leaves this twin identical to S03a (volume, faces, bounds and vertex fingerprint); cannot satisfy differs_from while preserving the requested defaults","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S04a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":16970.8}},{"id":"S04b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":17027.88}},{"id":"S04c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"A double hem has values the recipe leaves as they come; we check it by hand.","differs_from":"a"}},{"id":"S04d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"A teardrop hem has values the recipe leaves as they come; we check it by hand.","differs_from":"a"}},{"id":"S04e","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"A rolled hem has values the recipe leaves as they come; we check it by hand.","differs_from":"a"}},{"id":"S04f","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":16970.8,"manual":"Folding the hem the other way keeps the same size and volume, so we check the direction in the file by hand."}},{"id":"S04g","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"A longer hem has values the recipe leaves as they come; we check it by hand.","differs_from":"a"}},{"id":"S05a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}],"flat":[116.95,76.95]}},{"id":"S06a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32}},{"id":"S06b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32}},{"id":"S06c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32,"manual":"The relief width doesn't change this part's size or volume, so we check the setting in the file by hand."}},{"id":"S06d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32,"manual":"The relief shape doesn't change this part's size or volume, so we check the setting in the file by hand."}},{"id":"S07a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11996.14,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S07b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11989.27,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S07c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11984.55,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S13a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11943.45,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S13b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11830.35,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S13c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11660.71,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S13d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11660.71,"bbox":[[0,0,0],[100,60,2]],"flat":[100,60]}},{"id":"A01a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A01b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A01c","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A01d","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A01e","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A02a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A02b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A03a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A03b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A04a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A04b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A05a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A05b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A06a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A06b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A07a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A07b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A08a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A08b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A09a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A09b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A10a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A10b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"S08a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"manual":"The size depends on which side the thickness went; we compare it by hand."}},{"id":"S08b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"manual":"The size depends on which side the thickness went; we compare it by hand."}},{"id":"S09a","scripted":false,"why_not":"Contour flange on an existing edge: no working call on Solid Edge 2026 in ordered sheet metal (z87, 2026-11-23, own hidden instance, 8 probe runs). ContourFlanges.Add has no edge argument (the edge comes from the profile start and the optional chained edge set); Add, AddEx and Add3 (with the key-point arguments) return E_FAIL with the chained edge set missing, as a typed Edge[] or as the single edge, and RPC_E_SERVERFAULT with an Object[]; tried with extent to end of edge (14) and finite (13), both projection sides, bend relief square/none and corner relief none/closed from FlangeFeatureConstants, explicit neutral factor, close-corner and mitre arguments, and the open up-20-then-10 profile on the end plane at x = 0, on a parallel plane, on a plane normal to the edge, starting at z = 0 or 2, with the wall on either side of the edge and the lip toward +Y or -Y, with and without the profile check; AddSync and AddSyncEx are the synchronous-mode calls (E_POINTER or the same fault in ordered mode). The same profile builds as a base contour flange (Models.AddBaseContourFlange, used for S08), so the failure is the edge-attached call; two stacked flanges would give the C shape but not a contour flange, so the recipe is not built that way","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"bbox":[[0,null,0],[100,null,null]],"manual":"The flange shape depends on the edge options; we compare it by hand."}},{"id":"S09b","scripted":false,"why_not":"Contour flange on an existing edge: no working call on Solid Edge 2026 in ordered sheet metal (z87, 2026-11-23, own hidden instance, 8 probe runs). ContourFlanges.Add has no edge argument (the edge comes from the profile start and the optional chained edge set); Add, AddEx and Add3 (with the key-point arguments) return E_FAIL with the chained edge set missing, as a typed Edge[] or as the single edge, and RPC_E_SERVERFAULT with an Object[]; tried with extent to end of edge (14) and finite (13), both projection sides, bend relief square/none and corner relief none/closed from FlangeFeatureConstants, explicit neutral factor, close-corner and mitre arguments, and the open up-20-then-10 profile on the end plane at x = 0, on a parallel plane, on a plane normal to the edge, starting at z = 0 or 2, with the wall on either side of the edge and the lip toward +Y or -Y, with and without the profile check; AddSync and AddSyncEx are the synchronous-mode calls (E_POINTER or the same fault in ordered mode). The same profile builds as a base contour flange (Models.AddBaseContourFlange, used for S08), so the failure is the edge-attached call; two stacked flanges would give the C shape but not a contour flange, so the recipe is not built that way","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"bbox":[[0,null,0],[100,null,null]],"manual":"The flange shape depends on the edge options; we compare it by hand."}},{"id":"S10a","scripted":false,"why_not":"Probed on Solid Edge 2026: Bends.Add takes one bend-line profile sketched on a flat face, an angle, a fixed side, a moving side and a direction, and folds that one sheet about the line (a 100 x 60 plate with a line at y 30 folded 90 degrees gave bounds y 28.477 to 60, z 0 to 31.523); Tabs has only AddTab (one more flat face), and no member of Bends, Tabs, Flanges, ContourFlanges or Unbends takes two separate faces and joins them with a bend","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"bbox":[[0,0,0],[100,null,30]],"manual":"The bend depends on its options; we compare it by hand."}},{"id":"S11a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"volume":15390.62,"bbox":[[0,0,0],[100,76.95,2]]}},{"id":"S11b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"volume":15428.32,"bbox":[[0,0,0],[100,null,20]]}},{"id":"S12a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"volume":14780.78,"bbox":[[0,0,0],[100,null,20]]}},{"id":"S14a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{}},{"id":"S15a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{}},{"id":"S15b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{}},{"id":"X01a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":2000,"bbox":[[0,0,0],[50,10,5]]}},{"id":"X01b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":2000,"bbox":[[0,0,0],[50,10,5]]}},{"id":"X01c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":1000,"bbox":[[30,0,0],[50,10,5]]}},{"id":"X02a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5607.3,"bbox":[[-20,-15,0],[20,15,5]],"hints":[{"volume":6000,"text":"The block is solid: the extrude took the disc too. Take only the region between the circle and the rectangle."}]}},{"id":"X02b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":392.7,"bbox":[[-5,-5,0],[5,5,5]]}},{"id":"X02c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-20,-15,0],[20,15,5]]}},{"id":"X03a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":500,"bbox":[[20,10,0],[30,20,5]]}},{"id":"X03b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":3000,"bbox":[[0,0,0],[30,20,5]]}},{"id":"X03c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5500,"bbox":[[0,0,0],[50,30,5]]}},{"id":"X04a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6500,"bbox":[[-10,-15,0],[10,15,15]]}},{"id":"X04b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5700,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"X05a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[0,0,0],[50,20,10]]}},{"id":"X05b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":8000,"bbox":[[0,0,0],[50,20,15]]}},{"id":"X06a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":785.4,"bbox":[[-10,0,0],[10,10,5]]}},{"id":"X06b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":785.4,"bbox":[[-10,0,0],[10,10,5]]}},{"id":"X06c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":1392.7,"bbox":[[-15,-5,0],[15,5,5]]}},{"id":"X07a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"X07b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"X08a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5980.69,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"X08b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5946.35,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"X09a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"bbox":[[null,null,0],[null,null,5]]}},{"id":"X10a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10f","scripted":false,"why_not":"Measured on Solid Edge 2026 (z87): the helix protrusion call (Models.AddFiniteBaseHelix) with a zero height still builds a helix pitch x turns tall, so it makes no flat spiral; with a taper angle or taper by ratio it adds no solid at all; and HelicalCurves.AddSpiralCurve (the flat spiral curve, all three of its methods) fails with an invalid index because a new part has no reference axis to give it (RefAxes.Count is 0)","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10g","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X11a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X11b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X12a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X12b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X12c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X13a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X13b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X14a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X14b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X15a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X15b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"E01a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"E01b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,-5],[10,15,5]]}},{"id":"E01c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":8400,"bbox":[[-10,-15,-4],[10,15,10]]}},{"id":"E01d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":7200,"bbox":[[-10,-15,0],[10,15,12]]}},{"id":"E01e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":9000,"bbox":[[-10,-15,-3],[10,15,12]]}},{"id":"E01f","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5572.76,"bbox":[[-10,-15,0],[10,15,10]],"hints":[{"volume":6447.65,"text":"The taper went outward, so the block widens as it rises. Use \u22125\u00b0 (or flip the taper) so it narrows."}]}},{"id":"E02a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":9015.93,"bbox":[[-10,-15,0],[10,15,15]],"hints":[{"volume":7005.31,"text":"The cylinder joined the block. For a, the operation is New Solid, so it stays a second body."}]}},{"id":"E02b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":7005.31,"bbox":[[-10,-15,0],[10,15,15]]}},{"id":"E02c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":3989.38,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"E02d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":2010.62,"bbox":[[-8,-8,0],[8,8,10]]}},{"id":"E02e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":3989.38,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"E03a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":60000,"bbox":[[0,0,0],[100,60,10]],"hints":[{"volume":18000,"text":"Only the x 0\u202630 side is left. For a, the method is Split Solid, so both bodies stay."},{"volume":42000,"text":"Only the x 30\u2026100 side is left. For a, the method is Split Solid, so both bodies stay."}]}},{"id":"E03b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":18000,"bbox":[[0,0,0],[30,60,10]],"hints":[{"volume":42000,"text":"The wrong side was removed: b keeps x 0\u202630 and removes the +X side."}]}},{"id":"E03c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":42000,"bbox":[[30,0,0],[100,60,10]],"hints":[{"volume":18000,"text":"The wrong side was removed: c keeps x 30\u2026100 and removes the \u2212X side."}]}},{"id":"E03d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":60000,"bbox":[[0,0,0],[100,60,10]],"manual":"Splitting with a surface gives the same bodies as the work plane, so we check the method in the file by hand."}},{"id":"E03e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":60000,"manual":"Splitting with a surface gives the same two solids as the work plane (the surface is removed afterwards), so it looks the same as E03a and we check the method in the file by hand."}},{"id":"F01a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"F01b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":7200,"bbox":[[-10,-15,0],[10,15,12]]}},{"id":"F04a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5803.65,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"F04b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5671.7,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"F04c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5882.19,"bbox":[[-10,-15,0],[10,15,10]],"hints":[{"volume":5803.65,"text":"The hole goes all the way through. Set Extents to Distance, depth 6."}]}},{"id":"F04d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5803.65,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"F04e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5872.36,"bbox":[[-10,-15,0],[10,15,10]],"hints":[{"volume":5901.85,"text":"The 6 mm reached the drill tip rather than where the tip starts. Note on the card how Fusion measured it; we check this one by hand."},{"volume":5882.19,"text":"The hole has a flat bottom. Set Drill Point to Angle, 118\u00b0."}]}},{"id":"F10a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"F10b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"F10c","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"F10d","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"F10e","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"F10f","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"F10g","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"F10h","scripted":false,"why_not":"A rigid joint turned by an angle about Z cannot be a locked Solid Edge relationship: measured on z87 (2026-11-23), Relations3d.AddAngular between the pin and block reference planes reports the angle (30) and solves, but the solver turns the pin to a multiple of 90 degrees (0 or 180, or 90 or -90 for crossed planes, over about 100 flag combinations); between the coordinate-system X axes it stays unsolved (missing geometry); an axial relation with FixedRotate locks the turn at 0 or 90; and a rigid set does not hold the pin to the grounded block. The offset alone builds (planar mate with offset 5), but the turn would stay free, which is not a rigid joint","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"D01a","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F01a","stem":"F01a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"F01a.par","parts":[{"id":"F01a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F01a","views":[{"type":"base","orientation":"Front","scale":"1:1"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D01b","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F01a","stem":"F01a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"F01a.par","parts":[{"id":"F01a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F01a","views":[{"type":"base","orientation":"Front","scale":"1:1"},{"type":"projected","orientation":"Top"},{"type":"projected","orientation":"Right"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D01c","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F01a","stem":"F01a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"F01a.par","parts":[{"id":"F01a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F01a","views":[{"type":"base","orientation":"Front","scale":"1:1"},{"type":"projected","orientation":"isometric"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D01d","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F01a","stem":"F01a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"F01a.par","parts":[{"id":"F01a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A3","orientation":"portrait_if_available","model":"F01a","views":[{"type":"base","orientation":"Front","scale":"1:1"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D01e","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F01a","stem":"F01a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"F01a.par","parts":[{"id":"F01a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F01a","views":[{"type":"base","orientation":"Front","scale":"1:1"},{"type":"detail","center":"base_top_right_corner","diameter":5,"scale":"2:1"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D01f","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F01a","stem":"F01a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"F01a.par","parts":[{"id":"F01a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F01a","views":[{"type":"base","orientation":"Front","scale":"1:1"}],"dimensions":[{"type":"linear","value":20,"axis":"width"},{"type":"linear","value":10,"axis":"height"}],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D01g","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F01a","stem":"F01a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"F01a.par","parts":[{"id":"F01a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F01a","views":[{"type":"base","orientation":"Front","scale":"1:1"}],"dimensions":[],"note":{"text":"TEST NOTE","leader":"base_top_edge"},"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D01h","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F01a","stem":"F01a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"F01a.par","parts":[{"id":"F01a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F01a","views":[{"type":"base","orientation":"Front","scale":"1:1"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":{"title":"D01H","part_number":"P-001","designer":"VOL"},"export":null,"edit":null,"update":false}},{"id":"D02a","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F01a","stem":"F01a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"F01a.par","parts":[{"id":"F01a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F01a","views":[{"type":"base","orientation":"Front","scale":"1:1"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]},{"number":2,"size":"A4","orientation":"landscape","model":"F01a","views":[{"type":"base","model":"F01a","orientation":"Top","scale":"1:1"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D03a","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F04a","stem":"F04a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"},{"type":"hole","at":[0,0,10],"on_face":{"face":{"contains":[0,0,10],"normal":"+Z"}},"hole_type":"simple","dia":5,"through_all":true}],"file":"F04a.par","parts":[{"id":"F04a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"},{"type":"hole","at":[0,0,10],"on_face":{"face":{"contains":[0,0,10],"normal":"+Z"}},"hole_type":"simple","dia":5,"through_all":true}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F04a","views":[{"type":"base","orientation":"Front","scale":"1:1"},{"type":"section","label":"A-A","line":{"x":0,"direction":"vertical"},"placement":"beside"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D03b","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F04a","stem":"F04a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"},{"type":"hole","at":[0,0,10],"on_face":{"face":{"contains":[0,0,10],"normal":"+Z"}},"hole_type":"simple","dia":5,"through_all":true}],"file":"F04a.par","parts":[{"id":"F04a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"},{"type":"hole","at":[0,0,10],"on_face":{"face":{"contains":[0,0,10],"normal":"+Z"}},"hole_type":"simple","dia":5,"through_all":true}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F04a","views":[{"type":"base","orientation":"Front","scale":"1:1"},{"type":"section","label":"A-A","line":{"x":0,"direction":"vertical"},"placement":"beside"}],"dimensions":[{"view":"A-A","type":"linear","value":5,"across":"hole"}],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D03c","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F04a","stem":"F04a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"},{"type":"hole","at":[0,0,10],"on_face":{"face":{"contains":[0,0,10],"normal":"+Z"}},"hole_type":"simple","dia":5,"through_all":true}],"file":"F04a.par","parts":[{"id":"F04a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"},{"type":"hole","at":[0,0,10],"on_face":{"face":{"contains":[0,0,10],"normal":"+Z"}},"hole_type":"simple","dia":5,"through_all":true}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F04a","views":[{"type":"base","orientation":"Front","scale":"1:1"},{"type":"section","label":"A-A","line":{"x":0,"direction":"vertical"},"placement":"beside"}],"dimensions":[{"view":"A-A","type":"linear","value":5,"across":"hole"}],"note":null,"parts_list":null,"balloons":[],"centerlines":[{"view":"A-A","axis":"hole"}]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D04a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":9608.63,"bbox":[[0,0,0],[40,30,30]]}},{"id":"D05a","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"D04a","stem":"D04a","kind":"part","ops":[{"type":"sketch","plane":"XZ","entities":[{"type":"line","a":[0,0,0],"b":[40,0,0]},{"type":"line","a":[40,0,0],"b":[40,0,5]},{"type":"line","a":[40,0,5],"b":[5,0,5]},{"type":"line","a":[5,0,5],"b":[5,0,30]},{"type":"line","a":[5,0,30],"b":[0,0,30]},{"type":"line","a":[0,0,30],"b":[0,0,0]}],"dims":true},{"type":"extrude","profile":"last","distance":30,"direction":"+","op":"new","extent":"distance","axis":"Y"},{"type":"hole","at":[25,15,5],"on_face":{"face":{"contains":[25,15,5],"normal":"+Z"}},"hole_type":"simple","dia":6,"through_all":true}],"file":"D04a.par","parts":[{"id":"D04a","ops":[{"type":"sketch","plane":"XZ","entities":[{"type":"line","a":[0,0,0],"b":[40,0,0]},{"type":"line","a":[40,0,0],"b":[40,0,5]},{"type":"line","a":[40,0,5],"b":[5,0,5]},{"type":"line","a":[5,0,5],"b":[5,0,30]},{"type":"line","a":[5,0,30],"b":[0,0,30]},{"type":"line","a":[0,0,30],"b":[0,0,0]}],"dims":true},{"type":"extrude","profile":"last","distance":30,"direction":"+","op":"new","extent":"distance","axis":"Y"},{"type":"hole","at":[25,15,5],"on_face":{"face":{"contains":[25,15,5],"normal":"+Z"}},"hole_type":"simple","dia":6,"through_all":true}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"D04a","views":[{"type":"base","orientation":"show_L","scale":"1:1"},{"type":"projected","direction":"vertical"},{"type":"projected","direction":"beside"}],"dimensions":[{"type":"linear","value":40,"between":[[0,0,0],[40,0,0]]},{"type":"linear","value":30,"between":[[0,0,0],[0,0,30]]},{"type":"linear","value":5,"between":[[40,0,0],[40,0,5]]},{"type":"linear","value":25,"between":[[0,15,5],[25,15,5]]}],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":{"format":"DXF","version":[2018,2000],"scale":"1:1","text":"not_exploded"},"edit":null,"update":false}},{"id":"D06a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":21214.6,"bbox":[[0,0,0],[60,40,10]]}},{"id":"D07a","scripted":false,"why_not":"The radius dimension: Dimensions.AddRadius and Dimensions.AddRadialDiameter on the view circle both raise the TabletPC inking error (Solid Edge 2026 raised \"TabletPC inking error code. Initialization failure\" (HRESULT 0x80040223) on the test machine, also after Activate on the document and the sheet, and also with the Solid Edge window visible: re-measured on z87 on 2026-11-23 hidden and visible, same error); Dimensions.AddCircularDiameter works but reads the diameter (10 mm), not the radius 5 the recipe asks for, and AddDistanceBetweenObjects from the centre is a linear dimension, not a radius","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{}},{"id":"D08a","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F10a","stem":"F10a","kind":"assembly","ops":[{"type":"assembly","component":{"name":"block","grounded":true,"ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}},{"type":"assembly","component":{"name":"pin","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"circle","c":[0,0,0],"r":2.5}],"dims":true},{"type":"extrude","profile":"last","distance":20,"direction":"+","op":"new","extent":"distance"}]}},{"type":"app_specific","app":"fusion","op":"joint","params":{"type":"rigid","a":{"component":"pin","at":[0,0,0]},"b":{"component":"block","at":[0,0,10]},"axis":"Z"}}],"file":"F10a.asm","parts":[{"id":"F10a-block","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]},{"id":"F10a-pin","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"circle","c":[0,0,0],"r":2.5}],"dims":true},{"type":"extrude","profile":"last","distance":20,"direction":"+","op":"new","extent":"distance"}]}],"components":[{"name":"block","file":"F10a-block.par","at":[0,0,0],"grounded":true},{"name":"pin","file":"F10a-pin.par","at":[0,0,10],"grounded":false}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F10a","views":[{"type":"base","orientation":"Front","scale":"1:1"}],"dimensions":[],"note":null,"parts_list":{"placement":"top_right"},"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D08b","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F10a","stem":"F10a","kind":"assembly","ops":[{"type":"assembly","component":{"name":"block","grounded":true,"ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}},{"type":"assembly","component":{"name":"pin","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"circle","c":[0,0,0],"r":2.5}],"dims":true},{"type":"extrude","profile":"last","distance":20,"direction":"+","op":"new","extent":"distance"}]}},{"type":"app_specific","app":"fusion","op":"joint","params":{"type":"rigid","a":{"component":"pin","at":[0,0,0]},"b":{"component":"block","at":[0,0,10]},"axis":"Z"}}],"file":"F10a.asm","parts":[{"id":"F10a-block","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]},{"id":"F10a-pin","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"circle","c":[0,0,0],"r":2.5}],"dims":true},{"type":"extrude","profile":"last","distance":20,"direction":"+","op":"new","extent":"distance"}]}],"components":[{"name":"block","file":"F10a-block.par","at":[0,0,0],"grounded":true},{"name":"pin","file":"F10a-pin.par","at":[0,0,10],"grounded":false}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F10a","views":[{"type":"base","orientation":"Front","scale":"1:1"}],"dimensions":[],"note":null,"parts_list":{"placement":"top_right"},"balloons":["block","pin"],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D09a","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"D09-part","stem":"D09a-D09-part","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"D09a-D09-part.par","parts":[{"id":"D09a-D09-part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"D09-part","views":[{"type":"base","orientation":"Front","scale":"1:1"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D09b","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"D09-part","stem":"D09b-D09-part","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"D09b-D09-part.par","parts":[{"id":"D09b-D09-part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"D09-part","views":[{"type":"base","orientation":"Front","scale":"1:1"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":{"name":"D09-part","feature":"extrude","distance":12},"update":true}}]
'@
[SolidEdgeFixtureBuilder]::Run($OutputFolder, $designs)
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$run = [SolidEdgeFixtureBuilder]::RunFolder
# ZipFile.CreateFromDirectory under Windows PowerShell 5.1 writes backslash entry names (measured on z87, .NET 4.8:
# 'build_solidedge-...\A01a.asm'), which the zip format forbids and unzip/Python read as one flat name. Entries are written
# one by one with forward slashes, under the run folder's name.
$top = Split-Path -Leaf $run
$za = [IO.Compression.ZipFile]::Open(($run + '.zip'), [IO.Compression.ZipArchiveMode]::Create)
try {
    foreach ($f in @(Get-ChildItem -LiteralPath $run -Recurse -File)) {
        $rel = $f.FullName.Substring($run.TrimEnd('\').Length + 1).Replace('\', '/')
        [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($za, $f.FullName, ($top + '/' + $rel), [IO.Compression.CompressionLevel]::Optimal)
    }
} finally { $za.Dispose() }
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
