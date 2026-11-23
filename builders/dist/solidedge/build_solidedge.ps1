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
    Public Const BuilderVersion As String = "2026.11.23.7"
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
    Private Function StepSolidCount(ByVal stepPath As String) As Integer
1487: Return System.Text.RegularExpressions.Regex.Matches(File.ReadAllText(stepPath), "=\s*MANIFOLD_SOLID_BREP\s*\(").Count
    End Function
    ' Measured on z87 (Solid Edge 2026): the STEP export of a part split into two bodies writes only one of them (E03a holds
    ' 42000 + 18000 mm3; its STEP held one 18000 solid; the Parasolid export holds both; hiding, activating, renaming or
    ' recomputing a body changes nothing). When the STEP holds fewer solids than the part has bodies, every body is exported
    ' on its own (Model.SaveBody to Parasolid, re-entered through the metric part template, saved as STEP by Solid Edge) and
    ' those solids are joined into one shape representation of one STEP file.
    Private Sub CompleteStepBodies(ByVal app As Object, ByVal doc As Object, ByVal id As String, ByVal row As Dictionary(Of String, Object))
        ' The bodies are the models MeasurePart counts: a model whose body has no readable range (the tool body an
        ' intersect consumed, E02d) is not a body of the part.
1497: Dim models As New List(Of Object)()
        For i As Integer = 1 To CInt(doc.Models.Count)
            Try
1500: Dim probe(2), probe2(2) As Double
                doc.Models.Item(i).Body.GetExactRange(probe, probe2)
                models.Add(doc.Models.Item(i))
            Catch unreadable As System.Runtime.InteropServices.COMException
            End Try
        Next
1506: Dim bodies As Integer = models.Count
1507: Dim stepPath As String = Path.Combine(RunFolder, id & ".step")
1508: If bodies <= 1 OrElse StepSolidCount(stepPath) >= bodies Then Return
1509: stepName = "STEP/each body"
1510: Dim written As Integer = StepSolidCount(stepPath)
1511: Dim template As String = ImportTemplate("*metric part.par")
1512: If template Is Nothing Then Throw New Exception("the STEP holds " & CStr(written) & " of " & CStr(bodies) & " bodies, and no installed metric part template can re-enter one body")
1513: Dim pieces As New List(Of String)()
1514: Dim scratch As New List(Of String)()
        Try
            For i As Integer = 1 To bodies
1517: Dim stem As String = Path.Combine(RunFolder, id & "-body" & CStr(i))
                models(i - 1).SaveBody(stem, System.Reflection.Missing.Value, System.Reflection.Missing.Value)
1519: Dim xt As String = stem & ".x_t"
1520: If Not File.Exists(xt) Then xt = stem
1521: If Not File.Exists(xt) Then Throw New Exception("Model.SaveBody wrote no Parasolid file for body " & CStr(i))
                scratch.Add(xt)
                scratch.Add(stem & ".log")
                scratch.Add(stem & ".step")
1525: Dim one As Object = app.Documents.OpenWithTemplate(xt, template, False)
                Try
1527: BlankProperties(one)
                    one.SaveAs(stem & ".step")
                Finally
                    one.Close(False, System.Reflection.Missing.Value, False)
                End Try
1532: If StepSolidCount(stem & ".step") <> 1 Then Throw New Exception("the STEP of body " & CStr(i) & " alone holds " & CStr(StepSolidCount(stem & ".step")) & " solids")
                pieces.Add(File.ReadAllText(stem & ".step"))
            Next
            File.WriteAllText(stepPath, MergeStepSolids(pieces), New System.Text.UTF8Encoding(False))
        Finally
            For Each f As String In scratch
                Try
1539: If File.Exists(f) Then File.Delete(f)
                Catch
                End Try
            Next
        End Try
1544: If StepSolidCount(stepPath) <> bodies Then Throw New Exception("the joined STEP holds " & CStr(StepSolidCount(stepPath)) & " solids, expected " & CStr(bodies))
        row("step_note") = "Solid Edge's STEP export wrote " & CStr(written) & " of the " & CStr(bodies) & " bodies; the STEP joins each body's own Solid Edge STEP"
        LogMessage(id & ": " & CStr(row("step_note")))
    End Sub
    ' Joins the solids of several STEP files written by Solid Edge into the first file: every entity reachable from each
    ' further MANIFOLD_SOLID_BREP is renumbered past the first file's numbers and appended, and the solids are added to the
    ' first file's ADVANCED_BREP_SHAPE_REPRESENTATION. Units and context are the first file's (every piece is a metric part).
    Private Function MergeStepSolids(ByVal texts As List(Of String)) As String
1552: Dim entityPattern As New System.Text.RegularExpressions.Regex("#(\d+)\s*=\s*(.*?);\s*(?=#\d+\s*=|ENDSEC\s*;)", System.Text.RegularExpressions.RegexOptions.Singleline)
1553: Dim refPattern As New System.Text.RegularExpressions.Regex("#(\d+)")
1554: Dim baseText As String = texts(0)
1555: Dim maxId As Integer = 0
        For Each m As System.Text.RegularExpressions.Match In entityPattern.Matches(baseText)
            maxId = Math.Max(maxId, CInt(m.Groups(1).Value))
        Next
1559: Dim added As New System.Text.StringBuilder()
1560: Dim newSolids As New List(Of String)()
        For t As Integer = 1 To texts.Count - 1
1562: Dim entities As New Dictionary(Of Integer, String)()
            For Each m As System.Text.RegularExpressions.Match In entityPattern.Matches(texts(t))
                entities(CInt(m.Groups(1).Value)) = m.Groups(2).Value
            Next
1566: Dim keep As New SortedSet(Of Integer)()
1567: Dim todo As New Stack(Of Integer)()
            For Each kv As KeyValuePair(Of Integer, String) In entities
1569: If System.Text.RegularExpressions.Regex.IsMatch(kv.Value, "^MANIFOLD_SOLID_BREP\s*\(") Then
                    todo.Push(kv.Key)
                    newSolids.Add("#" & CStr(kv.Key + maxId))
                End If
            Next
1574: If todo.Count = 0 Then Throw New Exception("a body's STEP holds no MANIFOLD_SOLID_BREP")
            While todo.Count > 0
1576: Dim n As Integer = todo.Pop()
1577: If keep.Contains(n) Then Continue While
1578: If Not entities.ContainsKey(n) Then Throw New Exception("a body's STEP refers to #" & CStr(n) & ", which it does not define")
                keep.Add(n)
                For Each r As System.Text.RegularExpressions.Match In refPattern.Matches(entities(n))
                    todo.Push(CInt(r.Groups(1).Value))
                Next
            End While
1584: Dim offset As Integer = maxId
            For Each n As Integer In keep
1586: Dim body As String = refPattern.Replace(entities(n), Function(r As System.Text.RegularExpressions.Match) "#" & CStr(CInt(r.Groups(1).Value) + offset))
                added.Append("#" & CStr(n + offset) & "=" & body & ";" & vbLf)
            Next
            For Each kv As KeyValuePair(Of Integer, String) In entities
                maxId = Math.Max(maxId, offset + kv.Key)
            Next
        Next
1593: Dim shape As New System.Text.RegularExpressions.Regex("(=\s*ADVANCED_BREP_SHAPE_REPRESENTATION\s*\(\s*'[^']*'\s*,\s*\()([^)]*)(\))")
1594: If shape.Matches(baseText).Count <> 1 Then Throw New Exception("the first body's STEP has " & CStr(shape.Matches(baseText).Count) & " ADVANCED_BREP_SHAPE_REPRESENTATION entities, expected 1")
1595: Dim merged As String = shape.Replace(baseText, Function(m As System.Text.RegularExpressions.Match) m.Groups(1).Value & m.Groups(2).Value & "," & String.Join(",", newSolids.ToArray()) & m.Groups(3).Value)
1596: Dim dataEnd As Integer = merged.LastIndexOf("ENDSEC;")
1597: If dataEnd < 0 Then Throw New Exception("the first body's STEP has no ENDSEC")
1598: Return merged.Substring(0, dataEnd) & added.ToString() & merged.Substring(dataEnd)
    End Function
    Private Sub Readback(ByVal app As Object, ByVal id As String, ByVal nativeSuffix As String, ByVal row As Dictionary(Of String, Object))
        ' Reopen what was just saved (native, then the STEP translated back in) and compare with the pre-save measurement.
1602: Dim measured As Dictionary(Of String, Object) = CType(row("measured"), Dictionary(Of String, Object))
1603: Dim report As New Dictionary(Of String, Object)()
        For Each suffix As String In New String() {nativeSuffix, ".step"}
1605: Dim doc As Object = Nothing
1606: Dim misses As New List(Of String)()
1607: Dim kind As String = If(suffix = ".step", "STEP", "native")
            Try
1609: stepName = "readback/open " & kind
1610: Dim target As String = Path.Combine(RunFolder, id & suffix)
1611: If suffix <> ".step" AndAlso nativeSuffix <> ".asm" Then
                    ' A saved part or sheet metal file always carries its solid in the PARASOLID storage (stream STREAM0.P_B, stored as UTF-16 names in the
                    ' directory). A file without it opens as an empty part (a loft once saved that way), so it never counts as built.
1614: If Not BytesContain(File.ReadAllBytes(target), System.Text.Encoding.Unicode.GetBytes("STREAM0.P_B")) Then Throw New Exception(id & " saved native file has no solid body stream (PARASOLID/STREAM0.P_B)")
                End If
1616: If suffix = ".step" Then
1617: Dim template As String = ImportTemplate(If(nativeSuffix = ".asm", "*metric assembly.asm", "*metric part.par"))
1618: If template Is Nothing Then
                        report(kind) = "skipped: no installed metric template for STEP import"
                        Continue For
                    End If
1622: doc = app.Documents.OpenWithTemplate(target, template, False)
                Else
1624: doc = app.Documents.Open(target)
                End If
1626: stepName = "readback/measure " & kind
1627: If nativeSuffix = ".asm" Then
                    ' A suppressed or excluded occurrence is not counted by the live session but is stored in the file, so a
                    ' reopened assembly may hold more occurrences, never fewer.
1630: If CInt(doc.Occurrences.Count) < CInt(measured("components")) Then misses.Add(id & " " & kind & " components: measured " & CStr(doc.Occurrences.Count) & ", expected at least " & CStr(measured("components")))
1631: If suffix <> ".step" Then CompareNumber(misses, id & " native relationships", doc.Relations3d.Count, measured("relationships"), 0)
                    report(kind) = New Dictionary(Of String, Object) From {{"components", CInt(doc.Occurrences.Count)}}
                Else
1634: Dim got As Dictionary(Of String, Object) = MeasurePart(doc)
1635: If suffix = ".step" AndAlso CInt(measured("bodies")) > 1 Then
                        ' Measured on z87: Solid Edge re-enters a STEP of several bodies as one body (Import Boolean Solids joins them), so the
                        ' reopened STEP only has to be a solid no bigger than the part; the file itself must hold one solid per body.
1638: Dim solids As Integer = StepSolidCount(target)
1639: If solids <> CInt(measured("bodies")) Then misses.Add(id & " STEP solids: " & CStr(solids) & " in the file, expected " & CStr(measured("bodies")))
1640: If CDbl(got("volume")) <= 0 OrElse CDbl(got("volume")) > CDbl(measured("volume")) * 1.0001 Then misses.Add(id & " STEP volume: measured " & CStr(got("volume")) & ", expected a solid of at most " & CStr(measured("volume")))
                        report(kind) = New Dictionary(Of String, Object) From {{"volume", got("volume")}, {"bbox", got("bbox")}, {"faces", got("faces")}, {"solids", solids}, {"note", "several-body part: the file holds one solid per body; Solid Edge re-enters it as one body, so only a size bound is checked on the reopened STEP"}}
1642: If misses.Count > 0 Then Throw New Exception("saved " & kind & " readback differs: " & String.Join("; ", misses.ToArray()))
                        Continue For
                    End If
                    CompareNumber(misses, id & " " & kind & " volume", got("volume"), measured("volume"), Math.Abs(CDbl(measured("volume"))) * 0.0001)
1646: Dim lowGot As Double() = DirectCast(DirectCast(got("bbox"), Object())(0), Double()), highGot As Double() = DirectCast(DirectCast(got("bbox"), Object())(1), Double())
1647: Dim lowWant As Double() = DirectCast(DirectCast(measured("bbox"), Object())(0), Double()), highWant As Double() = DirectCast(DirectCast(measured("bbox"), Object())(1), Double())
                    For k As Integer = 0 To 2
                        CompareNumber(misses, id & " " & kind & " bbox low[" & CStr(k) & "]", lowGot(k), lowWant(k), 0.01)
                        CompareNumber(misses, id & " " & kind & " bbox high[" & CStr(k) & "]", highGot(k), highWant(k), 0.01)
                    Next
1652: If suffix <> ".step" Then CompareNumber(misses, id & " native faces", got("faces"), measured("faces"), 0)
                    report(kind) = New Dictionary(Of String, Object) From {{"volume", got("volume")}, {"bbox", got("bbox")}, {"faces", got("faces")}}
                End If
            Finally
1656: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
            End Try
1658: If misses.Count > 0 Then Throw New Exception("saved " & kind & " readback differs: " & String.Join("; ", misses.ToArray()))
        Next
        row("readback") = report
    End Sub
    Private Function CompareExpected(ByVal measured As Dictionary(Of String, Object), ByVal expected As Object) As List(Of String)
1663: Dim misses As New List(Of String)()
1664: If expected.ContainsKey("volume") AndAlso expected("volume") IsNot Nothing Then CompareNumber(misses, "volume", measured("volume"), expected("volume"), Math.Abs(CDbl(expected("volume"))) * VolumeTolerance)
1665: If expected.ContainsKey("bbox") AndAlso expected("bbox") IsNot Nothing Then
            For i As Integer = 0 To 1
                For k As Integer = 0 To 2
                    CompareNumber(misses, "bbox[" & i & "][" & k & "]", measured("bbox")(i)(k), expected("bbox")(i)(k), LengthTolerance)
                Next
            Next
        End If
1672: If expected.ContainsKey("size") AndAlso expected("size") IsNot Nothing Then
            For k As Integer = 0 To 2
                CompareNumber(misses, "size[" & k & "]", measured("size")(k), expected("size")(k), LengthTolerance)
            Next
        End If
        For Each key As String In New String() {"bodies", "faces", "edges"}
1678: If expected.ContainsKey(key) Then CompareNumber(misses, key, measured(key), expected(key), 0)
        Next
1680: If expected.ContainsKey("solidworks_sheet") Then
1681: If Not measured.ContainsKey("solidworks_sheet") Then
                misses.Add("sheet settings: measured missing, expected native sheet settings")
            Else
                For Each key As String In New String(){"thickness","bend_radius","k_factor"}
1685: If expected("solidworks_sheet").ContainsKey(key) Then CompareNumber(misses,"sheet." & key,measured("solidworks_sheet")(key),expected("solidworks_sheet")(key),If(key="k_factor",0.00000001,LengthTolerance))
                Next
            End If
        End If
1689: If expected.ContainsKey("flat") AndAlso expected("flat") IsNot Nothing Then
1690: If Not measured.ContainsKey("flat") Then
                misses.Add("flat: measured missing, expected flat dimensions")
            Else
                For k As Integer=0 To 1
                    CompareNumber(misses,"flat[" & k & "]",measured("flat")(k),expected("flat")(k),LengthTolerance)
                Next
            End If
        End If
1698: Return misses
    End Function

    ' ---- Drawings (Draft documents). Everything below is read by the emitter from solidedge_draft.vb. Lengths are metres in the API.
    Private draftDims As New List(Of Object)()

    Private Function DNum(ByVal v As Object) As Double
1705: Return Convert.ToDouble(v, Globalization.CultureInfo.InvariantCulture)
    End Function
    Private Function DDict(ByVal v As Object) As Dictionary(Of String, Object)
1708: Return CType(v, Dictionary(Of String, Object))
    End Function
    Private Function DList(ByVal v As Object) As Object()
1711: If v Is Nothing Then Return New Object() {}
1712: Return CType(v, Object())
    End Function
    Private Function DHas(ByVal d As Dictionary(Of String, Object), ByVal key As String) As Boolean
1715: Return d.ContainsKey(key) AndAlso d(key) IsNot Nothing
    End Function
    Private Function DScale(ByVal text As Object) As Double
1718: If text Is Nothing Then Return 1.0
1719: Dim p As String() = CStr(text).Split(":"c)
1720: Return DNum(p(0)) / DNum(p(1))
    End Function
    Private Function DSheetCode(ByVal size As String, ByVal orientation As String) As Integer
1723: Dim tall As Boolean = orientation.StartsWith("portrait")
1724: If size = "A4" Then Return If(tall, 28, 29)
1725: If size = "A3" Then Return If(tall, 30, 31)
1726: If size = "Letter" Then Return If(tall, 12, 13)
1727: Throw New Exception("Sheet size " & size & " is not mapped")
    End Function
    Private Function DTemplate() As String
1730: Dim p As String = Path.Combine(Path.GetDirectoryName(programFolder), "Template", "ISO Metric", "iso metric draft.dft")
1731: If Not File.Exists(p) Then Throw New Exception("The installed Solid Edge has no ISO Metric draft template")
1732: Return p
    End Function
    Private Sub DBuildPart(ByVal app As Object, ByVal partId As String)
1735: Dim target As String = Path.Combine(RunFolder, partId & ".par")
1736: If File.Exists(target) Then Return
1737: Dim doc As Object = Nothing
        Try
1739: stepName = "draft model " & partId
            currentRecipe = partId
1741: doc = app.Documents.Add("SolidEdge.PartDocument")
1742: doc.ModelingMode = 2
            InitializeInterop(app)
1744: BuildDesign(doc, partId)
1745: BlankProperties(doc)
1746: doc.SaveAs(target)
            ' The STEP copy is the reference a reader's result is compared with, as for every other recipe.
1748: stepName = "draft model STEP " & partId
1749: BlankProperties(doc)
1750: doc.SaveAs(Path.ChangeExtension(target, ".step"))
        Finally
            currentRecipe = ""
1753: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
        End Try
    End Sub
    Private Sub DBuildModel(ByVal app As Object, ByVal model As Dictionary(Of String, Object))
        For Each part As Object In DList(model("parts"))
            DBuildPart(app, CStr(DDict(part)("id")))
        Next
1760: If CStr(model("kind")) <> "assembly" Then Return
1761: Dim target As String = Path.Combine(RunFolder, CStr(model("file")))
1762: If File.Exists(target) Then Return
1763: Dim doc As Object = Nothing
        Try
1765: stepName = "draft assembly " & CStr(model("name"))
1766: doc = app.Documents.Add("SolidEdge.AssemblyDocument")
1767: BlankProperties(doc)
1768: doc.SaveAs(target)
            For Each c As Object In DList(model("components"))
1770: Dim comp As Dictionary(Of String, Object) = DDict(c)
1771: Dim occ As Object = doc.Occurrences.AddByFilename(Dependency(Path.GetFileNameWithoutExtension(CStr(comp("file")))))
                ClearInitialRelations(occ)
1773: Dim at As Object() = DList(comp("at"))
                occ.PutTransform(DNum(at(0)) / 1000, DNum(at(1)) / 1000, DNum(at(2)) / 1000, 0, 0, 0)
1775: If CBool(comp("grounded")) Then doc.Relations3d.AddGround(occ)
            Next
1777: BlankProperties(doc)
1778: doc.SaveAs(target)
1779: stepName = "draft assembly STEP " & CStr(model("name"))
1780: BlankProperties(doc)
1781: doc.SaveAs(Path.ChangeExtension(target, ".step"))
        Finally
1783: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
        End Try
    End Sub
    Private Function DLines(ByVal view As Object) As List(Of Double())
        ' straight edges of a view: x1,y1,x2,y2 in metres in the view's own sheet frame
1788: Dim result As New List(Of Double())()
1789: Dim lines As Object = view.DVLines2d
        For i As Integer = 1 To CInt(lines.Count)
1791: Dim x1, y1, x2, y2 As Double
            lines.Item(i).GetStartPoint(x1, y1)
            lines.Item(i).GetEndPoint(x2, y2)
            result.Add(New Double() {x1, y1, x2, y2})
        Next
1796: Return result
    End Function
    Private Function DLineIndex(ByVal view As Object, ByVal horizontal As Boolean, ByVal length As Double, ByVal pick As String) As Integer
        ' index (1 based) of the horizontal or vertical edge of the wanted length; pick = min/max of the cross coordinate
1800: Dim best As Integer = 0, bestCross As Double = 0
1801: Dim all As List(Of Double()) = DLines(view)
        For i As Integer = 0 To all.Count - 1
1803: Dim l As Double() = all(i)
1804: Dim len As Double = Math.Sqrt((l(2) - l(0)) ^ 2 + (l(3) - l(1)) ^ 2)
1805: Dim isH As Boolean = Math.Abs(l(3) - l(1)) < 0.0000001
1806: Dim isV As Boolean = Math.Abs(l(2) - l(0)) < 0.0000001
1807: If Math.Abs(len - length) > 0.00001 Then Continue For
1808: If horizontal AndAlso Not isH Then Continue For
1809: If Not horizontal AndAlso Not isV Then Continue For
1810: Dim cross As Double = If(horizontal, l(1), l(0))
1811: If best = 0 OrElse (pick = "min" AndAlso cross < bestCross) OrElse (pick = "max" AndAlso cross > bestCross) Then
                best = i + 1
                bestCross = cross
            End If
        Next
1816: If best = 0 Then Throw New Exception("no " & If(horizontal, "horizontal", "vertical") & " edge of length " & CStr(Math.Round(length * 1000, 3)) & " mm in the view")
1817: Return best
    End Function
    Private Function DDump(ByVal view As Object) As String
1820: Dim parts As New List(Of String)()
        For Each l As Double() In DLines(view)
            parts.Add("(" & CStr(Math.Round(l(0) * 1000, 2)) & "," & CStr(Math.Round(l(1) * 1000, 2)) & ")-(" & CStr(Math.Round(l(2) * 1000, 2)) & "," & CStr(Math.Round(l(3) * 1000, 2)) & ")")
        Next
1824: Dim circles As Object = view.DVCircles2d
        For i As Integer = 1 To CInt(circles.Count)
1826: Dim cx, cy As Double
            circles.Item(i).GetCenterPoint(cx, cy)
            parts.Add("circle@" & CStr(Math.Round(cx * 1000, 2)) & "," & CStr(Math.Round(cy * 1000, 2)))
        Next
1830: Return String.Join(" ", parts.ToArray())
    End Function
    Private Function DDimValue(ByVal d As Object) As Double
1833: Return CDbl(d.Value)
    End Function
    Private Sub DMakeHoleCenterline(ByVal sh As Object, ByVal view As Object)
        ' The centerline of a hole seen in section: Centerlines.AddBetweenTwoParallelLines on the two wall edges (the two vertical edges closest to the view centre line).
1837: Dim all As List(Of Double()) = DLines(view)
1838: Dim first As Integer = 0, second As Integer = 0
        For i As Integer = 0 To all.Count - 1
1840: If Math.Abs(all(i)(2) - all(i)(0)) < 0.0000001 AndAlso Math.Abs(all(i)(3) - all(i)(1)) > 0.0000001 Then
1841: If first = 0 OrElse Math.Abs(all(i)(0)) < Math.Abs(all(first - 1)(0)) - 0.0000001 Then
                    second = first
                    first = i + 1
                ElseIf second = 0 OrElse Math.Abs(all(i)(0)) < Math.Abs(all(second - 1)(0)) - 0.0000001 Then
                    second = i + 1
                End If
            End If
        Next
1849: If first = 0 OrElse second = 0 Then Throw New Exception("the section view shows no pair of hole wall edges for a centerline")
        ' Measured on Solid Edge 2026: AddBetweenTwoParallelLines, AddBetweenTwoLines, AddByStart(End) and CenterMarks all raise the TabletPC
        ' inking error and leave the document unsaveable; Add with two points saves and reads back. The line runs along the hole axis (the middle
        ' of the two walls), 2 mm past the walls at both ends, in sheet coordinates (the edge lists are relative to the view origin).
1853: Dim ox, oy As Double
        view.GetOrigin(ox, oy)
1855: Dim axisX As Double = (all(first - 1)(0) + all(second - 1)(0)) / 2
1856: Dim lowY As Double = Math.Min(Math.Min(all(first - 1)(1), all(first - 1)(3)), Math.Min(all(second - 1)(1), all(second - 1)(3)))
1857: Dim highY As Double = Math.Max(Math.Max(all(first - 1)(1), all(first - 1)(3)), Math.Max(all(second - 1)(1), all(second - 1)(3)))
        sh.CenterLines.Add(ox + axisX, oy + lowY - 0.002, 0, ox + axisX, oy + highY + 0.002, 0)
    End Sub
    Private Function DMakeDimension(ByVal sh As Object, ByVal views As List(Of Object), ByVal spec As Dictionary(Of String, Object), ByVal model As String) As Dictionary(Of String, Object)
1861: Dim kind As String = CStr(spec("type"))
1862: stepName = "dimension " & kind & If(DHas(spec, "across"), " across the hole", If(DHas(spec, "between"), " between points", ""))
1863: Dim want As Double = If(DHas(spec, "value"), DNum(spec("value")), 0.0)
1864: Dim view As Object = views(0)
1865: Dim d As Object = Nothing
1866: Dim record As New Dictionary(Of String, Object) From {{"type", kind}, {"want", want}}
1867: If DHas(spec, "view") AndAlso views.Count > 1 Then view = views(views.Count - 1)
1868: If DHas(spec, "across") Then
            ' distance between the two wall edges of the hole in the section view
1870: Dim verticals As New List(Of Integer)()
1871: Dim all As List(Of Double()) = DLines(view)
            For i As Integer = 0 To all.Count - 1
1873: If Math.Abs(all(i)(2) - all(i)(0)) < 0.0000001 AndAlso Math.Abs(Math.Abs(all(i)(3) - all(i)(1)) - 0.01) < 0.00001 AndAlso Math.Abs(all(i)(0)) < want / 1000 * 0.51 Then verticals.Add(i + 1)
            Next
1875: If verticals.Count < 2 Then Throw New Exception("the section view shows " & CStr(verticals.Count) & " hole wall edges, expected 2")
1876: Dim a As Object = view.DVLines2d.Item(verticals(0)), b As Object = view.DVLines2d.Item(verticals(1))
            ' Measured on Solid Edge 2026: with keyPoint False the call reads the whole 10 mm height of the walls, not the gap between them;
            ' with keyPoint True on the lower end point of each wall it reads the gap (5 mm).
1879: Dim xa, ya, xb, yb, xe, ye As Double
            a.GetStartPoint(xa, ya)
            a.GetEndPoint(xe, ye)
1882: If ye < ya Then
                xa = xe
                ya = ye
            End If
            b.GetStartPoint(xb, yb)
            b.GetEndPoint(xe, ye)
1888: If ye < yb Then
                xb = xe
                yb = ye
            End If
            d = sh.Dimensions.AddDistanceBetweenObjects(a, xa, ya, 0, True, b, xb, yb, 0, True)
        ElseIf kind = "radius" Then
            For Each candidate As Object In views
1895: If CInt(candidate.DVCircles2d.Count) > 0 Then view = candidate
            Next
1897: Dim circles As Object = view.DVCircles2d
1898: If CInt(circles.Count) < 1 Then Throw New Exception("the view shows no circle for a radius dimension")
            d = sh.Dimensions.AddRadius(circles.Item(1))
        ElseIf kind = "angle" Then
1901: Dim all As List(Of Double()) = DLines(view)
1902: Dim topIdx As Integer = 0, slopeIdx As Integer = 0
            For i As Integer = 0 To all.Count - 1
1904: Dim l As Double() = all(i)
1905: If Math.Abs(l(3) - l(1)) < 0.0000001 AndAlso (topIdx = 0 OrElse l(1) > all(topIdx - 1)(1)) Then topIdx = i + 1
1906: If Math.Abs(l(3) - l(1)) > 0.0000001 AndAlso Math.Abs(l(2) - l(0)) > 0.0000001 Then slopeIdx = i + 1
            Next
1908: If topIdx = 0 OrElse slopeIdx = 0 Then Throw New Exception("the view has no sloped edge or top edge for an angle")
1909: Dim t As Object = view.DVLines2d.Item(topIdx), s As Object = view.DVLines2d.Item(slopeIdx)
1910: Dim tx, ty, sx, sy As Double
            t.GetStartPoint(tx, ty)
            s.GetEndPoint(sx, sy)
            d = sh.Dimensions.AddAngleBetweenObjects(t, tx, ty, 0, False, s, sx, sy, 0, False)
        ElseIf kind = "aligned" Then
1915: Dim all As List(Of Double()) = DLines(view)
1916: Dim idx As Integer = 0
            For i As Integer = 0 To all.Count - 1
1918: Dim l As Double() = all(i)
1919: If Math.Abs(l(3) - l(1)) > 0.0000001 AndAlso Math.Abs(l(2) - l(0)) > 0.0000001 Then idx = i + 1
            Next
1921: If idx = 0 Then Throw New Exception("the view shows no sloped edge")
            d = sh.Dimensions.AddLength(view.DVLines2d.Item(idx))
        ElseIf DHas(spec, "between") Then
1924: Dim p As Object() = DList(spec("between"))
1925: Dim p0 As Object() = DList(p(0)), p1 As Object() = DList(p(1))
1926: Dim dx As Double = Math.Abs(DNum(p1(0)) - DNum(p0(0))), dy As Double = Math.Abs(DNum(p1(1)) - DNum(p0(1))), dz As Double = Math.Abs(DNum(p1(2)) - DNum(p0(2)))
1927: If model = "D04a" AndAlso Math.Abs(DNum(p0(1)) - 15) < 0.001 AndAlso Math.Abs(DNum(p1(1)) - 15) < 0.001 Then
                For Each candidate As Object In views
1929: If CInt(candidate.DVCircles2d.Count) > 0 Then view = candidate
                Next
                ' hole centre from the back face (x = 0): in the top view, the left edge to the circle centre. Measured on Solid Edge 2026: keyPoint True on both
                ' objects reads the horizontal distance (25); keyPoint False on the edge reads 15 (the distance to the far edge).
1933: Dim circles As Object = view.DVCircles2d
1934: If CInt(circles.Count) < 1 Then Throw New Exception("the view shows no hole circle")
1935: Dim cx, cy As Double
                circles.Item(1).GetCenterPoint(cx, cy)
1937: Dim all As List(Of Double()) = DLines(view)
1938: Dim li As Integer = 0
                For i As Integer = 0 To all.Count - 1
1940: If Math.Abs(all(i)(2) - all(i)(0)) < 0.0000001 AndAlso (li = 0 OrElse all(i)(0) < all(li - 1)(0)) Then li = i + 1
                Next
1942: Dim le As Object = view.DVLines2d.Item(li)
1943: Dim lx, ly As Double
                le.GetStartPoint(lx, ly)
                d = sh.Dimensions.AddDistanceBetweenObjects(le, lx, cy, 0, True, circles.Item(1), cx, cy, 0, True)
            Else
                ' an edge of the model: pick the horizontal / vertical edge of that length, in the view that shows it
1948: Dim horizontal As Boolean = (dx > dz)
1949: Dim length As Double = Math.Max(dx, dz) / 1000
1950: Dim pickView As Object = view
1951: Dim index As Integer = 0
                For Each candidate As Object In views
                    Try
                        index = DLineIndex(candidate, horizontal, length, If(horizontal, "min", If(dz > 0 AndAlso Math.Abs(DNum(p0(0))) < 0.001, "min", "max")))
                        pickView = candidate
                        Exit For
                    Catch
                    End Try
                Next
1960: If index = 0 Then Throw New Exception("no view shows an edge of " & CStr(Math.Max(dx, dz)) & " mm")
                d = sh.Dimensions.AddLength(pickView.DVLines2d.Item(index))
            End If
        Else
            ' linear: width (horizontal) or height (vertical) of the view; without an axis, the bottom horizontal edge of that length
1965: Dim horizontal As Boolean = (Not DHas(spec, "axis")) OrElse (CStr(spec("axis")) = "width")
1966: Dim index As Integer = DLineIndex(view, horizontal, want / 1000, "min")
            d = sh.Dimensions.AddLength(view.DVLines2d.Item(index))
        End If
1969: Dim got As Double = DDimValue(d)
1970: If kind = "angle" Then
            record("got") = got * 180.0 / Math.PI
            record("unit") = "deg"
        Else
            record("got") = got * 1000
            record("unit") = "mm"
        End If
1977: Dim wantCmp As Double = want
1978: If kind = "angle" Then
            ' between the top edge and the sloped edge of the plate: 135 degrees inside the part (45 as the supplement)
1980: Dim g As Double = CDbl(record("got"))
            record("want") = 135.0
1982: If Math.Abs(g - 135.0) > 0.05 AndAlso Math.Abs(g - 45.0) > 0.05 Then Throw New Exception("angle dimension reads " & CStr(Math.Round(g, 4)) & " degrees, expected 135 (or 45)")
        Else
1984: If Math.Abs(CDbl(record("got")) - want) > 0.01 Then Throw New Exception(kind & " dimension reads " & CStr(Math.Round(CDbl(record("got")), 4)) & " mm, expected " & CStr(want) & "; view edges " & DDump(view))
        End If
1986: Return record
    End Function

    Private Sub DDraftRun(ByVal app As Object, ByVal id As String, ByVal data As Dictionary(Of String, Object), ByVal row As Dictionary(Of String, Object))
1990: Dim notes As New List(Of String)()
1991: Dim models As New Dictionary(Of String, Dictionary(Of String, Object))()
        For Each m As Object In DList(data("models"))
1993: Dim md As Dictionary(Of String, Object) = DDict(m)
            models(CStr(md("name"))) = md
            DBuildModel(app, md)
        Next
1997: Dim dft As Object = Nothing
1998: Dim sheetsData As Object() = DList(data("sheets"))
1999: Dim dftPath As String = Path.Combine(RunFolder, id & ".dft")
2000: Dim pdfPath As String = Path.Combine(RunFolder, id & ".pdf")
2001: Dim files As New List(Of String)()
2002: Dim dimRecords As New List(Of Object)()
2003: Dim viewCounts As New List(Of Object)()
2004: Dim extentBefore As String = ""
        Try
2006: stepName = "Documents.Add draft"
            dft = app.Documents.Add("SolidEdge.DraftDocument", DTemplate())
2008: Dim links As New Dictionary(Of String, Object)()
2009: Dim projection As String = ""
            Try
2011: Dim pv As Integer = CInt(dft.FilePreferences.DVProjectionAngle)
                projection = Convert.ToString([Enum].GetName(ApiType("DrawingViewProjectionAngleConstants"), pv)) & "=" & CStr(pv)
            Catch ex As Exception
                projection = "unknown"
            End Try
            notes.Add("projection angle " & projection)
2017: Dim firstAngle As Boolean = projection.ToLowerInvariant().Contains("first")
2018: Dim number As Integer = 0
            For Each s As Object In sheetsData
                number += 1
2021: Dim sd As Dictionary(Of String, Object) = DDict(s)
2022: stepName = "sheet " & CStr(number)
2023: Dim sh As Object
2024: If number = 1 Then
                    sh = dft.ActiveSheet
                Else
                    sh = dft.Sheets.Add("Sheet" & CStr(number), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value)
                    sh.Activate()
                End If
                sh.SheetSetup.SheetSizeOption = DSheetCode(CStr(sd("size")), CStr(sd("orientation")))
2031: Dim w As Double = CDbl(sh.SheetSetup.SheetWidth), h As Double = CDbl(sh.SheetSetup.SheetHeight)
2032: Dim modelName As String = CStr(sd("model"))
2033: Dim model As Dictionary(Of String, Object) = models(modelName)
2034: Dim modelPath As String = Path.Combine(RunFolder, CStr(model("file")))
2035: If Not links.ContainsKey(modelPath) Then links(modelPath) = dft.ModelLinks.Add(modelPath)
2036: Dim ml As Object = links(modelPath)
2037: Dim isAssembly As Boolean = (CStr(model("kind")) = "assembly")
2038: Dim viewObjs As New List(Of Object)()
2039: Dim baseView As Object = Nothing
2040: Dim baseScale As Double = 1.0
2041: Dim bw As Double = 0, bh As Double = 0
2042: Dim bx As Double = 0, by As Double = h * 0.5
                For Each vv As Object In DList(sd("views"))
2044: Dim v As Dictionary(Of String, Object) = DDict(vv)
2045: Dim t As String = CStr(v("type"))
2046: stepName = "sheet " & CStr(number) & " view " & t
2047: Dim scale As Double = If(DHas(v, "scale"), DScale(v("scale")), baseScale)
2048: Dim dv As Object = Nothing
2049: If t = "base" Then
2050: Dim orient As Integer = 4
2051: If DHas(v, "orientation") Then
2052: Dim o As String = CStr(v("orientation"))
2053: If o = "Top" Then orient = 1
2054: If o = "Front" Then orient = 4
                        ElseIf modelName = "D06a" Then
                            orient = 1
                        End If
                        bx = 0.05 + 0.04
2059: If baseView Is Nothing AndAlso viewObjs.Count = 0 Then
                            bx = If(w > 0.25, w * 0.30, w * 0.38)
                        End If
2062: If isAssembly Then
                            dv = sh.DrawingViews.AddAssemblyView(ml, orient, scale, bx, by, 0, "", False, 0)
                        Else
                            dv = sh.DrawingViews.AddPartView(ml, orient, scale, bx, by, 0)
                        End If
2067: If baseView Is Nothing Then
                            baseView = dv
                            baseScale = scale
                        End If
2071: Dim x0, y0, x1, y1 As Double
                        dv.Range(x0, y0, x1, y1)
                        bw = x1 - x0
                        bh = y1 - y0
                    ElseIf t = "projected" Then
2076: If baseView Is Nothing Then Throw New Exception("a projected view needs a base view")
2077: Dim ratio As Double = scale / baseScale
2078: Dim fold As Integer
2079: Dim px As Double, py As Double
2080: Dim dir As String = If(DHas(v, "direction"), CStr(v("direction")), If(CStr(v("orientation")) = "Top", "vertical", If(CStr(v("orientation")) = "Right", "beside", "iso")))
2081: If dir = "iso" Then
                            dv = sh.DrawingViews.AddPartView(ml, 9, scale, w * 0.75, h * 0.62, 0)
                        Else
2084: Dim wantTop As Boolean = (dir = "vertical")
2085: If wantTop Then
                                fold = If(firstAngle AndAlso DHas(v, "orientation"), 2, 1)
                                px = bx
                                py = by + If(fold = 1, 1, -1) * (bh / 2 + Math.Max(bw, bh) * ratio / 2 + 0.02)
                            Else
                                fold = If(firstAngle AndAlso DHas(v, "orientation"), 4, 3)
                                px = bx + If(fold = 3, 1, -1) * (bw / 2 + Math.Max(bw, bh) * ratio / 2 + 0.02)
                                py = by
                            End If
                            dv = sh.DrawingViews.AddByFold(baseView, fold, px, py)
2095: If Math.Abs(ratio - 1.0) > 0.000001 Then
                                dv.ScaleFactor = scale
                            End If
                        End If
                    ElseIf t = "section" Then
2100: Dim cp As Object = baseView.CuttingPlanes.Add()
2101: Dim bx0, by0 As Double
                        baseView.GetOrigin(bx0, by0)
2103: Dim lx As Double = bx0 + DNum(DDict(v("line"))("x")) / 1000 * baseScale
                        cp.Profile.Lines2d.AddBy2Points(lx, by0 - bh / 2 - 0.01, lx, by0 + bh / 2 + 0.01)
                        cp.Caption = "A"
                        dv = cp.CreateView(0)
                        dv.SetOrigin(bx0 + bw / 2 + 0.04 + bw / 2, by0)
                    ElseIf t = "detail" Then
2109: Dim bx0, by0 As Double
                        baseView.GetOrigin(bx0, by0)
2111: Dim radius As Double = DNum(v("diameter")) / 2000 * baseScale
2112: Dim cx As Double = bx0 + bw / 2, cy As Double = by0 + bh / 2
                        dv = sh.DrawingViews.AddDetailView(baseView, cx, cy, radius, scale, bx0 + bw / 2 + 0.05, by0 + bh / 2 + 0.03, False)
                    Else
2115: Throw New Exception("view type " & t)
                    End If
                    viewObjs.Add(dv)
2118: If DHas(v, "labels") AndAlso CBool(v("labels")) Then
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
2133: stepName = "sheet " & CStr(number) & " dimension"
2134: Dim spec As Dictionary(Of String, Object) = DDict(dd)
2135: Dim target As New List(Of Object)()
2136: If DHas(spec, "view") AndAlso viewObjs.Count > 1 Then target.Add(viewObjs(0))
                    target.Add(viewObjs(If(DHas(spec, "view") AndAlso viewObjs.Count > 1, viewObjs.Count - 1, 0)))
2138: If Not DHas(spec, "view") Then
                        target.Clear()
                        For Each vo As Object In viewObjs
                            target.Add(vo)
                        Next
                    End If
                    dimRecords.Add(DMakeDimension(sh, target, spec, modelName))
                Next
                For Each cc As Object In DList(sd("centerlines"))
2147: stepName = "sheet " & CStr(number) & " centerline"
2148: Dim cview As Object = viewObjs(viewObjs.Count - 1)
                    DMakeHoleCenterline(sh, cview)
                Next
2151: If DHas(sd, "note") Then
2152: stepName = "sheet " & CStr(number) & " note"
2153: Dim note As Dictionary(Of String, Object) = DDict(sd("note"))
2154: Dim x0, y0, x1, y1 As Double
                    baseView.Range(x0, y0, x1, y1)
2156: Dim topIdx As Integer = 0
2157: Dim allLines As List(Of Double()) = DLines(baseView)
                    For i As Integer = 0 To allLines.Count - 1
2159: If Math.Abs(allLines(i)(3) - allLines(i)(1)) < 0.0000001 AndAlso (topIdx = 0 OrElse allLines(i)(1) > allLines(topIdx - 1)(1)) Then topIdx = i + 1
                    Next
2161: If topIdx = 0 Then Throw New Exception("the base view has no horizontal top edge")
2162: Dim tl As Object = baseView.DVLines2d.Item(topIdx)
2163: Dim tx, ty As Double
                    tl.GetStartPoint(tx, ty)
                    ' The note: a rectangle balloon whose text is the note and whose leader ends on the top edge. Measured on Solid Edge 2026:
                    ' Leaders.Add leaves the document unsaveable (TabletPC inking error), the rectangle balloon saves, exports to PDF and reads back.
2167: Dim balloonTypes As Type = ApiType("DimBalloonTypeConstants")
2168: Dim calloutType As Object = [Enum].Parse(balloonTypes, "igDimBalloonRectangle")
                    notes.Add("note drawn as a rectangle balloon with a leader to the top edge")
2170: Dim bal As Object = sh.Balloons.AddByTerminator(tl, (x0 + x1) / 2, ty, 0, True)
                    bal.BalloonType = CInt(calloutType)
                    bal.BalloonText = CStr(note("text"))
                    bal.SetFreeSpacePoint(x1 + 0.03, y1 + 0.02, 0)
                End If
2175: If DHas(sd, "parts_list") Then
2176: stepName = "sheet " & CStr(number) & " parts list"
2177: Dim pls As Object = Nothing
2178: Dim last As String = ""
                    For Each holder As Object In New Object() {dft, sh, baseView}
                        Try
                            pls = holder.PartsLists
2182: If pls IsNot Nothing Then Exit For
                        Catch ex As Exception
                            last = ex.Message
                        End Try
                    Next
2187: If pls Is Nothing Then Throw New Exception("no PartsLists collection on the draft document, sheet or view: " & last)
2188: Dim balloons As Integer = If(DList(sd("balloons")).Length > 0, 1, 0)
2189: Dim pl As Object = pls.Add(baseView, "", balloons, 1)
                    pl.SetOrigin(w - 0.12, h - 0.03)
                    pl.Update()
                End If
            Next
2194: If DHas(data, "edit") Then
2195: stepName = "edit the part and update the drawing"
2196: Dim edit As Dictionary(Of String, Object) = DDict(data("edit"))
2197: Dim v1 As Object = dft.Sheets.Item(1).DrawingViews.Item(1)
2198: Dim a0, b0, a1, b1 As Double
                v1.Range(a0, b0, a1, b1)
                extentBefore = CStr(Math.Round((a1 - a0) * 1000, 3)) & " x " & CStr(Math.Round((b1 - b0) * 1000, 3))
2201: Dim partFile As String = Path.Combine(RunFolder, CStr(DDict(DList(data("models"))(0))("file")))
2202: Dim partDoc As Object = app.Documents.Open(partFile)
                Try
2204: Dim ext As Object = partDoc.Models.Item(1).ExtrudedProtrusions.Item(1)
                    Try
                        ext.Depth = DNum(edit("distance")) / 1000
                    Catch ex As Exception
2208: Dim names As New List(Of String)()
                        For Each mi As System.Reflection.MemberInfo In ApiType("ExtrudedProtrusion").GetMembers()
2210: If System.Text.RegularExpressions.Regex.IsMatch(mi.Name, "Depth|Length|Distance|Extent|Dimension|Offset") Then names.Add(mi.Name)
                        Next
2212: Throw New Exception("ExtrudedProtrusion length not settable (" & ex.Message & "); members: " & String.Join(" ", names.ToArray()))
                    End Try
2214: BlankProperties(partDoc)
                    partDoc.Save()
                    ' The part's STEP copy follows the edit, so it stays the reference for the saved part.
2217: BlankProperties(partDoc)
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
2230: Dim extentAfter As String = CStr(Math.Round((a1 - a0) * 1000, 3)) & " x " & CStr(Math.Round((b1 - b0) * 1000, 3))
                notes.Add("view extent before the part edit " & extentBefore & " mm, after " & extentAfter & " mm")
2232: If extentBefore = extentAfter Then Throw New Exception("the drawing view did not change when its part was edited (" & extentBefore & " mm)")
            End If
            ' title block fields: the recipe's own values; author and company are the fixed builder identity
2235: stepName = "title block"
2236: BlankProperties(dft)
            dft.SummaryInfo.Author = "Fixture Builder"
            dft.SummaryInfo.Company = "Fixture Builder"
2239: Dim tb2 As Object = data("title_block")
2240: If TypeOf tb2 Is Dictionary(Of String, Object) Then
2241: Dim t2 As Dictionary(Of String, Object) = DDict(tb2)
2242: If DHas(t2, "title") Then dft.SummaryInfo.Title = CStr(t2("title"))
2243: If DHas(t2, "part_number") Then dft.SummaryInfo.DocumentNumber = CStr(t2("part_number"))
2244: If DHas(t2, "designer") Then dft.SummaryInfo.Manager = CStr(t2("designer"))
            End If
2246: stepName = "SaveAs draft"
            dft.SaveAs(dftPath)
            files.Add(id & ".dft")
2249: stepName = "SaveAs PDF"
            dft.SaveAs(pdfPath)
            files.Add(id & ".pdf")
2252: If DHas(data, "export") Then
2253: stepName = "export DXF"
                files.AddRange(DExportDxf(dft, id, sheetsData.Length))
            End If
        Finally
2257: If dft IsNot Nothing Then dft.Close(False, System.Reflection.Missing.Value, False)
        End Try
2259: stepName = "draft readback"
2260: Dim problems As List(Of String) = DReadback(app, id, dftPath, data, dimRecords, notes, pdfPath)
2261: Dim pdfInfo As New FileInfo(pdfPath)
2262: If Not pdfInfo.Exists OrElse pdfInfo.Length < 600 Then problems.Add("the exported PDF is empty (" & CStr(If(pdfInfo.Exists, pdfInfo.Length, -1)) & " bytes)")
        row("measured") = New Dictionary(Of String, Object) From {{"sheets", sheetsData.Length}, {"views", viewCounts.ToArray()}, {"dimensions", dimRecords.ToArray()}, {"pdf_bytes", pdfInfo.Length}}
        row("observations") = notes.ToArray()
2265: If problems.Count > 0 Then
            row("status") = "fail"
            row("mismatches") = problems
2268: Throw New Exception(String.Join("; ", problems.ToArray()))
        End If
        For Each m As Object In DList(data("models"))
2271: Dim md As Dictionary(Of String, Object) = DDict(m)
            For Each part As Object In DList(md("parts"))
                files.Add(CStr(DDict(part)("id")) & ".par")
2274: If File.Exists(Path.Combine(RunFolder, CStr(DDict(part)("id")) & ".step")) Then files.Add(CStr(DDict(part)("id")) & ".step")
            Next
2276: If CStr(md("kind")) = "assembly" Then
                files.Add(CStr(md("file")))
2278: If File.Exists(Path.Combine(RunFolder, Path.ChangeExtension(CStr(md("file")), ".step"))) Then files.Add(Path.ChangeExtension(CStr(md("file")), ".step"))
            End If
        Next
        row("files") = files.ToArray()
    End Sub
    Private Function DExportDxf(ByVal dft As Object, ByVal id As String, ByVal sheetCount As Integer) As List(Of String)
2284: Dim made As New List(Of String)()
2285: If sheetCount <= 1 Then
            dft.SaveCopyAs(Path.Combine(RunFolder, id & ".dxf"))
            made.Add(id & ".dxf")
        Else
2289: Dim folder As String = Path.Combine(RunFolder, id & "-dxf")
            Directory.CreateDirectory(folder)
            For n As Integer = 1 To sheetCount
                dft.Sheets.Item(n).Activate()
                dft.SaveCopyAs(Path.Combine(folder, id & "-sheet" & CStr(n) & ".dxf"))
            Next
2295: Dim asm As System.Reflection.Assembly = System.Reflection.Assembly.Load("System.IO.Compression.FileSystem, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b77a5c561934e089")
2296: Dim zipType As Type = asm.GetType("System.IO.Compression.ZipFile")
            zipType.GetMethod("CreateFromDirectory", New Type() {GetType(String), GetType(String)}).Invoke(Nothing, New Object() {folder, Path.Combine(RunFolder, id & ".zip")})
            made.Add(id & ".zip")
        End If
        For Each f As String In made
2301: If New FileInfo(Path.Combine(RunFolder, f)).Length = 0 Then Throw New Exception("export " & f & " is empty")
        Next
2303: Return made
    End Function
    Private Function DReadback(ByVal app As Object, ByVal id As String, ByVal path As String, ByVal data As Dictionary(Of String, Object), ByVal dimRecords As List(Of Object), ByVal notes As List(Of String), ByVal pdfPath As String) As List(Of String)
2306: Dim problems As New List(Of String)()
2307: Dim doc As Object = Nothing
        Try
2309: doc = app.Documents.Open(path)
2310: Dim sheetsData As Object() = DList(data("sheets"))
2311: Dim sheetCount As Integer = CInt(doc.Sheets.Count)
2312: Dim workSheets As New List(Of Object)()
            For i As Integer = 1 To sheetCount
2314: Dim sh As Object = doc.Sheets.Item(i)
2315: If CInt(sh.SectionType) = 0 Then workSheets.Add(sh)
            Next
2317: If workSheets.Count <> sheetsData.Length Then problems.Add("sheets: read back " & CStr(workSheets.Count) & ", expected " & CStr(sheetsData.Length))
2318: Dim dimsTotal As Integer = 0
            For i As Integer = 0 To Math.Min(workSheets.Count, sheetsData.Length) - 1
2320: Dim sh As Object = workSheets(i)
2321: Dim sd As Dictionary(Of String, Object) = DDict(sheetsData(i))
2322: Dim expectViews As Integer = DList(sd("views")).Length
2323: Dim gotViews As Integer = CInt(sh.DrawingViews.Count)
2324: If gotViews <> expectViews Then problems.Add("sheet " & CStr(i + 1) & " views: read back " & CStr(gotViews) & ", expected " & CStr(expectViews))
2325: Dim code As Integer = DSheetCode(CStr(sd("size")), CStr(sd("orientation")))
2326: If CInt(sh.SheetSetup.SheetSizeOption) <> code Then problems.Add("sheet " & CStr(i + 1) & " size code: read back " & CStr(sh.SheetSetup.SheetSizeOption) & ", expected " & CStr(code))
2327: Dim types As New List(Of String)()
                For k As Integer = 1 To gotViews
2329: Dim vw As Object = sh.DrawingViews.Item(k)
2330: Dim cap As String = ""
2331: If CInt(vw.DrawingViewType) = 4 Then
                        Try
                            cap = " caption " & CStr(vw.CaptionDisplayedTextPrimary)
                        Catch ex As Exception
                        End Try
                    End If
                    types.Add(CStr(CInt(vw.DrawingViewType)) & "@" & CStr(Math.Round(CDbl(vw.ScaleFactor), 4)) & cap)
                Next
                notes.Add("sheet " & CStr(i + 1) & " " & CStr(sd("size")) & " " & CStr(sd("orientation")) & " " & CStr(Math.Round(CDbl(sh.SheetSetup.SheetWidth) * 1000, 1)) & "x" & CStr(Math.Round(CDbl(sh.SheetSetup.SheetHeight) * 1000, 1)) & " mm, view type@scale: " & String.Join(", ", types.ToArray()))
2340: Dim expectScales As New List(Of Double)()
2341: Dim baseScale As Double = 1.0
                For Each vv As Object In DList(sd("views"))
2343: Dim v As Dictionary(Of String, Object) = DDict(vv)
2344: If DHas(v, "scale") Then
                        expectScales.Add(DScale(v("scale")))
2346: If CStr(v("type")) = "base" Then baseScale = DScale(v("scale"))
                    ElseIf CStr(v("type")) = "projected" OrElse CStr(v("type")) = "section" Then
                        expectScales.Add(baseScale)
                    End If
                Next
2351: Dim expectCenterlines As Integer = DList(sd("centerlines")).Length
2352: If expectCenterlines > 0 AndAlso CInt(sh.CenterLines.Count) <> expectCenterlines Then problems.Add("sheet " & CStr(i + 1) & " centerlines: read back " & CStr(sh.CenterLines.Count) & ", expected " & CStr(expectCenterlines))
2353: Dim gotDims As Integer = CInt(sh.Dimensions.Count)
                dimsTotal += gotDims
2355: Dim expectDims As Integer = DList(sd("dimensions")).Length
2356: If gotDims <> expectDims Then problems.Add("sheet " & CStr(i + 1) & " dimensions: read back " & CStr(gotDims) & ", expected " & CStr(expectDims))
2357: If DHas(sd, "note") Then
2358: Dim found As Boolean = False
                    For k As Integer = 1 To CInt(sh.Balloons.Count)
2360: If CStr(sh.Balloons.Item(k).BalloonText).Contains(CStr(DDict(sd("note"))("text"))) Then found = True
                    Next
2362: If Not found Then problems.Add("note text " & CStr(DDict(sd("note"))("text")) & " not found on the reopened sheet")
                End If
2364: If DHas(sd, "parts_list") Then
2365: Dim plc As Integer = 0
                    For Each holder As Object In New Object() {doc, sh}
                        Try
                            plc = Math.Max(plc, CInt(holder.PartsLists.Count))
                        Catch ex As Exception
                        End Try
                    Next
2372: If plc < 1 Then problems.Add("parts list missing after reopen")
2373: Dim expectBalloons As Integer = DList(sd("balloons")).Length
2374: If expectBalloons > 0 Then
2375: Dim bc As Integer = CInt(sh.Balloons.Count)
2376: If bc < expectBalloons Then problems.Add("balloons: read back " & CStr(bc) & ", expected " & CStr(expectBalloons))
                    End If
                End If
                ' dimension values as stored
2380: Dim stored As New List(Of String)()
                For k As Integer = 1 To gotDims
2382: Dim dm As Object = sh.Dimensions.Item(k)
                    stored.Add(CStr(Math.Round(CDbl(dm.Value) * 1000, 4)))
                Next
                notes.Add("sheet " & CStr(i + 1) & " dimension values as stored (m x 1000; an angle is in radians x 1000): " & String.Join(", ", stored.ToArray()))
2386: Dim recorded As Integer = 0
                For Each rec As Object In dimRecords
                    recorded += 1
                Next
            Next
2391: Dim tbd As Object = data("title_block")
2392: If TypeOf tbd Is Dictionary(Of String, Object) Then
2393: Dim t2 As Dictionary(Of String, Object) = DDict(tbd)
2394: If DHas(t2, "title") AndAlso CStr(doc.SummaryInfo.Title) <> CStr(t2("title")) Then problems.Add("title: read back " & CStr(doc.SummaryInfo.Title) & ", expected " & CStr(t2("title")))
2395: If DHas(t2, "part_number") AndAlso CStr(doc.SummaryInfo.DocumentNumber) <> CStr(t2("part_number")) Then problems.Add("part number: read back " & CStr(doc.SummaryInfo.DocumentNumber) & ", expected " & CStr(t2("part_number")))
2396: If DHas(t2, "designer") AndAlso CStr(doc.SummaryInfo.Manager) <> CStr(t2("designer")) Then problems.Add("designer: read back " & CStr(doc.SummaryInfo.Manager) & ", expected " & CStr(t2("designer")))
            End If
            notes.Add("author/company read back: " & CStr(doc.SummaryInfo.Author) & " / " & CStr(doc.SummaryInfo.Company))
2399: If DHas(data, "edit") Then
                ' Measured on Solid Edge 2026: a PDF saved from the drawing in the session that updated it after a part edit is 16 bytes;
                ' the same export from the reopened drawing is the full page.
                doc.UpdateAll(True)
2403: doc.SaveAs(pdfPath)
            End If
        Finally
2406: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
        End Try
2408: Return problems
    End Function

    Public Sub Run(ByVal output As String, ByVal payload As String)
2412: Dim app As Object = System.Runtime.InteropServices.Marshal.GetActiveObject("SolidEdge.Application")
2413: Dim oldAlerts As Boolean = CBool(app.DisplayAlerts)
2414: Dim serializer As New JavaScriptSerializer()
        serializer.MaxJsonLength = Integer.MaxValue
2416: Dim rows As New List(Of Object)()
        acceptedMeasurements.Clear()
        Try
            app.DisplayAlerts = False
2420: Dim version As String = CStr(app.Version)
2421: Dim parts As String() = version.Split("."c)
2422: If parts.Length <> 4 Then Throw New Exception("Expected Solid Edge aa.bb.cc.dd version")
2423: Dim build As String = parts(2) & "." & parts(3)
            ' Never reuse, empty or overwrite an existing folder: take the first free build_solidedge-<version>[-n].
2425: Dim stem As String = "build_solidedge-SolidEdge-" & BuilderVersion
2426: Dim attempt As Integer = 1
            Do
                RunFolder = Path.Combine(output, If(attempt = 1, stem, stem & "-" & CStr(attempt)))
2429: If Not Directory.Exists(RunFolder) AndAlso Not File.Exists(RunFolder) AndAlso Not File.Exists(RunFolder & ".zip") Then Exit Do
                attempt += 1
            Loop
            Directory.CreateDirectory(RunFolder)
            RunFolder = Path.GetFullPath(RunFolder)
            LogMessage("Output folder: " & RunFolder)
            For Each design As Object In CType(serializer.DeserializeObject(payload), Object())
2436: Dim id As String = CStr(design("id"))
                currentRecipe=id
2438: Dim row As New Dictionary(Of String, Object) From {{"id", id}, {"app", "SolidEdge"}, {"version", version}, {"build", build}, {"output", System.IO.Path.GetFileName(RunFolder)}, {"status", "not_scripted"}, {"error", CStr(design("why_not"))}, {"files", New String() {}}, {"seconds", 0.0}}
2439: Dim nativeSuffix As String = CStr(design("suffix"))
2440: Dim clock As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
2441: Dim doc As Object = Nothing
                Try
2443: If CBool(design("scripted")) AndAlso design.ContainsKey("draft") Then
                        DDraftRun(app, id, CType(design("draft"), Dictionary(Of String, Object)), row)
                        row("status") = "ok"
                        row("error") = ""
                    ElseIf CBool(design("scripted")) Then
2448: stepName = "Documents.Add"
2449: doc = app.Documents.Add(CStr(design("progid")))
2450: stepName = "ModelingMode"
2451: If CStr(design("suffix")) <> ".asm" Then doc.ModelingMode = 2
2452: stepName = "runtime interop"
                        InitializeInterop(app)
2454: If nativeSuffix=".asm" Then
                            stepName="privacy/initial assembly save"
2456: BlankProperties(doc)
2457: doc.SaveAs(Path.Combine(RunFolder,id & nativeSuffix))
                        End If
2459: BuildDesign(doc, id)
2460: If nativeSuffix=".asm" Then row("measured")=New Dictionary(Of String,Object) From {{"components",CInt(doc.Occurrences.Count)},{"relationships",CInt(doc.Relations3d.Count)},{"joints",jointRecords.ToArray()}}
2461: stepName = "measure/expect"
2462: If nativeSuffix <> ".asm" Then
2463: Dim measured As Dictionary(Of String, Object) = MeasurePart(doc)
2464: If nativeSuffix=".psm" Then MeasureSheet(doc,measured)
                            row("measured") = measured
2466: Dim misses As List(Of String) = CompareExpected(measured, design("expect"))
                            CompareTwin(id,measured,design("expect"),misses)
                            row("mismatches") = misses
2469: If misses.Count > 0 Then
                                row("status") = "fail"
2471: Throw New Exception(String.Join("; ", misses.ToArray()))
                            End If
                        End If
2474: stepName = "privacy/native"
2475: BlankProperties(doc)
2476: stepName = "SaveAs/native"
2477: doc.SaveAs(Path.Combine(RunFolder, id & nativeSuffix))
2478: stepName = "privacy/STEP"
2479: BlankProperties(doc)
2480: stepName = "SaveAs/STEP"
2481: doc.SaveAs(Path.Combine(RunFolder, id & ".step"))
2482: If nativeSuffix <> ".asm" Then CompleteStepBodies(app, doc, id, row)
                        For Each suffix As String In New String() {nativeSuffix, ".step"}
2484: Dim saved As New FileInfo(Path.Combine(RunFolder, id & suffix))
2485: If Not saved.Exists OrElse saved.Length = 0 Then Throw New Exception("Save did not produce " & id & suffix)
                        Next
                        row("status") = "ok"
                        row("error") = ""
                        row("files") = New String() {id & nativeSuffix, id & ".step"}
2490: If nativeSuffix<>".asm" Then acceptedMeasurements(id)=CType(row("measured"),Dictionary(Of String,Object))
                    End If
                Catch ex As Exception
                    LogDispatchFailure(ex, stepName)
2494: Dim location As Integer = Erl()
2495: If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
2496: Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex)
                    File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
2498: If CStr(row("status")) <> "fail" Then row("status") = If(ex.Data.Contains("ExpectationMismatch"),"fail",If(ex.Data.Contains("NotScripted"),"not_scripted","failed"))
2499: If nativeSuffix=".asm" Then row("joints")=jointRecords.ToArray()
                    row("error") = If(ex.Data.Contains("NotScripted"), SafeError(ex), errorText)
                Finally
2502: If doc IsNot Nothing Then
                        Try
2504: stepName = "Close"
2505: doc.Close(False, System.Reflection.Missing.Value, False)
                        Catch ex As Exception
2507: Dim errorText As String = id & ": Close: line " & CStr(Erl()) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = If(CStr(row("error")) = "", errorText, CStr(row("error")) & "; " & errorText)
                        End Try
                    End If
2513: If CStr(row("status")) = "ok" AndAlso nativeSuffix <> ".dft" Then
                        Try
                            Readback(app, id, nativeSuffix, row)
                        Catch ex As Exception
2517: Dim location As Integer = Erl()
2518: If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
2519: Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = errorText
                        End Try
                    End If
2525: If CStr(row("status")) = "failed" OrElse CStr(row("status")) = "fail" OrElse (CStr(row("status")) = "not_scripted" AndAlso CBool(design("scripted"))) Then
                        ' Close first: Windows may lock a partially saved document.
                        For Each suffix As String In New String() {nativeSuffix, ".step", ".pdf", ".dxf", ".zip"}
                            Try
                                File.Delete(Path.Combine(RunFolder, id & suffix))
                            Catch ex As Exception
2531: Dim errorText As String = id & ": cleanup: line " & CStr(Erl()) & ": " & SafeError(ex)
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
2553: Dim arc10, arc6, arc8, axial18, axis12, axis7, axisline11, axisline6, bend18, bend21, bend34, chamfer14, chamfer15, chamfer16, circle10, circle14, circle15, circle16, circle4, circle5, componentmodel12, componentmodel15, componentmodel19, componentmodel22, componentmodel6, componentmodel9, corner13, diagnostic13, diagnostic16, dimension11, dimension12, dimension13, dimension14, dimension15, dimension16, dimension17, dimension18, dimension19, dimension20, dimension21, dimension22, dimension24, dimension25, dimension28, dimension29, dimension5, dimension6, dimension7, dimension8, dimension9, edge10, edge12, edge13, edge14, edge15, edge16, edge23, edge26, edge27, edge28, edge29, edge7, extent13, face10, face12, face13, face14, face15, face16, face17, face19, face20, face21, face22, face23, face7, face9, feature10, feature12, feature14, feature16, feature18, feature19, feature20, feature22, feature24, feature25, feature27, feature31, feature7, feature8, feature9, filename1, filename4, flange14, flange17, ground3, ground6, hem17, hole16, hole19, hole20, hole24, hole26, holedata15, holedata18, holedata19, holedata23, holedata25, line10, line11, line12, line13, line14, line15, line16, line17, line18, line19, line20, line21, line22, line23, line24, line25, line26, line27, line4, line5, line6, line7, line8, line9, mirror20, mirror27, mirror28, mirror33, model, occurrence2, occurrence5, path1, pattern19, pattern22, pattern23, plane1, plane10, plane11, plane12, plane13, plane14, plane15, plane16, plane17, plane18, plane19, plane2, plane20, plane21, plane22, plane24, plane25, plane26, plane27, plane3, plane32, plane4, plane5, point13, point16, point17, point21, point23, profile12, profile13, profile14, profile15, profile16, profile19, profile20, profile22, profile23, profile3, profile4, profile7, ps11, ps12, ps13, ps14, ps15, ps18, ps19, ps2, ps21, ps22, ps3, ps6, rebend20, rebend33, reference11, reference14, reference17, reference21, reference24, reference8, relation12, relation25, round13, round14, round15, round16, round17, round30, spline4, thinwall13, unbend16, validation10, validation12, validation14, validation16, validation17, validation18, validation21, validation22, validation23, validation24, validation26, validation30, validation5, validation6, validation7, validation8, vertex14, vertex15, volume11, volume12, volume13, volume14, volume15, volume16, volume17, volume18, volume19, volume20, volume21, volume22, volume23, volume24, volume25, volume26, volume27, volume28, volume29, volume31, volume32, volume34, volume35, volume6, volume7, volume8, volume9, width114, width215 As Object
2554: Dim array1, array10, array100, array101, array102, array103, array104, array105, array106, array107, array108, array109, array11, array110, array111, array112, array113, array114, array115, array116, array117, array118, array119, array12, array120, array121, array122, array123, array124, array125, array126, array127, array128, array129, array13, array130, array131, array132, array133, array134, array135, array136, array137, array138, array139, array14, array140, array141, array142, array143, array144, array145, array146, array147, array148, array149, array15, array150, array151, array152, array153, array154, array155, array156, array157, array158, array159, array16, array160, array161, array162, array163, array164, array165, array166, array167, array168, array169, array17, array170, array171, array172, array173, array174, array175, array176, array177, array178, array179, array18, array180, array181, array182, array183, array184, array185, array186, array187, array188, array189, array19, array190, array191, array192, array193, array194, array195, array196, array197, array198, array199, array2, array20, array200, array201, array202, array203, array204, array205, array206, array207, array208, array209, array21, array210, array211, array212, array213, array214, array215, array216, array217, array218, array219, array22, array220, array221, array23, array24, array25, array26, array27, array28, array29, array3, array30, array31, array32, array33, array34, array35, array36, array37, array38, array39, array4, array40, array41, array42, array43, array44, array45, array46, array47, array48, array49, array5, array50, array51, array52, array53, array54, array55, array56, array57, array58, array59, array6, array60, array61, array62, array63, array64, array65, array66, array67, array68, array69, array7, array70, array71, array72, array73, array74, array75, array76, array77, array78, array79, array8, array80, array81, array82, array83, array84, array85, array86, array87, array88, array89, array9, array90, array91, array92, array93, array94, array95, array96, array97, array98, array99 As Array
        Try
        flangeDiagnosticText = ""
        jointRecords.Clear()
        Select Case id
            Case "P01a"
2560: stepName = "helpers.BasePlane"
2561: plane1 = BasePlane(doc, "XY")
2562: stepName = "doc.ProfileSets.Add"
2563: ps2 = doc.ProfileSets.Add()
2564: stepName = "ps2.Profiles.Add"
2565: profile3 = ps2.Profiles.Add(plane1)
2566: stepName = "profile3.Lines2d.AddBy2Points"
2567: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2568: stepName = "profile3.Lines2d.AddBy2Points"
2569: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2570: stepName = "profile3.Lines2d.AddBy2Points"
2571: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2572: stepName = "profile3.Lines2d.AddBy2Points"
2573: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2574: stepName = "profile3.Relations2d.AddKeypoint"
2575: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2576: stepName = "profile3.Relations2d.AddKeypoint"
2577: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2578: stepName = "profile3.Relations2d.AddKeypoint"
2579: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2580: stepName = "profile3.Relations2d.AddKeypoint"
2581: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2582: stepName = "profile3.Relations2d.AddFix"
2583: profile3.Relations2d.AddFix(line4)
2584: stepName = "profile3.Relations2d.AddFix"
2585: profile3.Relations2d.AddFix(line6)
2586: stepName = "profile3.Dimensions.Constraint"
2587: profile3.Dimensions.Constraint = False
2588: stepName = "profile3.Dimensions.AddLength"
2589: dimension8 = profile3.Dimensions.AddLength(line4)
2590: stepName = "profile3.Dimensions.AddLength"
2591: dimension9 = profile3.Dimensions.AddLength(line5)
2592: stepName = "profile3.End"
2593: validation10 = profile3.[End](12)
2594: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2595: stepName = "profile3.Visible"
2596: profile3.Visible = False
2597: stepName = "helpers.BodyVolume"
2598: volume11 = BodyVolume(doc)
2599: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2600: array1 = TypedArray("Profile", New Object() {profile3})
2601: model = doc.Models.AddFiniteExtrudedProtrusion(1, array1, PlaneSide(plane1, 2, 2), 0.01)
2602: stepName = "helpers.CheckFeature"
2603: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2604: stepName = "model.ExtrudedProtrusions.Item"
2605: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P01b"
2607: stepName = "helpers.BasePlane"
2608: plane1 = BasePlane(doc, "XY")
2609: stepName = "doc.ProfileSets.Add"
2610: ps2 = doc.ProfileSets.Add()
2611: stepName = "ps2.Profiles.Add"
2612: profile3 = ps2.Profiles.Add(plane1)
2613: stepName = "profile3.Lines2d.AddBy2Points"
2614: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2615: stepName = "profile3.Lines2d.AddBy2Points"
2616: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2617: stepName = "profile3.Lines2d.AddBy2Points"
2618: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2619: stepName = "profile3.Lines2d.AddBy2Points"
2620: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2621: stepName = "profile3.Relations2d.AddKeypoint"
2622: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2623: stepName = "profile3.Relations2d.AddKeypoint"
2624: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2625: stepName = "profile3.Relations2d.AddKeypoint"
2626: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2627: stepName = "profile3.Relations2d.AddKeypoint"
2628: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2629: stepName = "profile3.Relations2d.AddFix"
2630: profile3.Relations2d.AddFix(line4)
2631: stepName = "profile3.Relations2d.AddFix"
2632: profile3.Relations2d.AddFix(line6)
2633: stepName = "profile3.Dimensions.Constraint"
2634: profile3.Dimensions.Constraint = False
2635: stepName = "profile3.Dimensions.AddLength"
2636: dimension8 = profile3.Dimensions.AddLength(line4)
2637: stepName = "profile3.Dimensions.AddLength"
2638: dimension9 = profile3.Dimensions.AddLength(line5)
2639: stepName = "profile3.End"
2640: validation10 = profile3.[End](12)
2641: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2642: stepName = "profile3.Visible"
2643: profile3.Visible = False
2644: stepName = "helpers.BodyVolume"
2645: volume11 = BodyVolume(doc)
2646: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2647: array2 = TypedArray("Profile", New Object() {profile3})
2648: model = doc.Models.AddFiniteExtrudedProtrusion(1, array2, PlaneSide(plane1, 2, 2), 0.012)
2649: stepName = "helpers.CheckFeature"
2650: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2651: stepName = "model.ExtrudedProtrusions.Item"
2652: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P02a"
2654: stepName = "helpers.BasePlane"
2655: plane1 = BasePlane(doc, "XZ")
2656: stepName = "doc.ProfileSets.Add"
2657: ps2 = doc.ProfileSets.Add()
2658: stepName = "ps2.Profiles.Add"
2659: profile3 = ps2.Profiles.Add(plane1)
2660: stepName = "profile3.Lines2d.AddBy2Points"
2661: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
2662: stepName = "profile3.Lines2d.AddBy2Points"
2663: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
2664: stepName = "profile3.Lines2d.AddBy2Points"
2665: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
2666: stepName = "profile3.Lines2d.AddBy2Points"
2667: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
2668: stepName = "profile3.Relations2d.AddKeypoint"
2669: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2670: stepName = "profile3.Relations2d.AddKeypoint"
2671: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2672: stepName = "profile3.Relations2d.AddKeypoint"
2673: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2674: stepName = "profile3.Relations2d.AddKeypoint"
2675: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2676: stepName = "profile3.Relations2d.AddFix"
2677: profile3.Relations2d.AddFix(line4)
2678: stepName = "profile3.Relations2d.AddFix"
2679: profile3.Relations2d.AddFix(line6)
2680: stepName = "profile3.Dimensions.Constraint"
2681: profile3.Dimensions.Constraint = False
2682: stepName = "profile3.Dimensions.AddLength"
2683: dimension8 = profile3.Dimensions.AddLength(line4)
2684: stepName = "profile3.Dimensions.AddLength"
2685: dimension9 = profile3.Dimensions.AddLength(line5)
2686: stepName = "profile3.End"
2687: validation10 = profile3.[End](12)
2688: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2689: stepName = "profile3.Visible"
2690: profile3.Visible = False
2691: stepName = "profile3.Lines2d.AddBy2Points"
2692: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
2693: stepName = "profile3.SetAxisOfRevolution"
2694: axis12 = profile3.SetAxisOfRevolution(axisline11)
2695: stepName = "helpers.BodyVolume"
2696: volume13 = BodyVolume(doc)
2697: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
2698: array3 = TypedArray("Profile", New Object() {profile3})
2699: model = doc.Models.AddFiniteRevolvedProtrusion(1, array3, axis12, 2, 6.283185307179586)
2700: stepName = "helpers.CheckFeature"
2701: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
2702: stepName = "model.RevolvedProtrusions.Item"
2703: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P02b"
2705: stepName = "helpers.BasePlane"
2706: plane1 = BasePlane(doc, "XZ")
2707: stepName = "doc.ProfileSets.Add"
2708: ps2 = doc.ProfileSets.Add()
2709: stepName = "ps2.Profiles.Add"
2710: profile3 = ps2.Profiles.Add(plane1)
2711: stepName = "profile3.Lines2d.AddBy2Points"
2712: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
2713: stepName = "profile3.Lines2d.AddBy2Points"
2714: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
2715: stepName = "profile3.Lines2d.AddBy2Points"
2716: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
2717: stepName = "profile3.Lines2d.AddBy2Points"
2718: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
2719: stepName = "profile3.Relations2d.AddKeypoint"
2720: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2721: stepName = "profile3.Relations2d.AddKeypoint"
2722: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2723: stepName = "profile3.Relations2d.AddKeypoint"
2724: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2725: stepName = "profile3.Relations2d.AddKeypoint"
2726: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2727: stepName = "profile3.Relations2d.AddFix"
2728: profile3.Relations2d.AddFix(line4)
2729: stepName = "profile3.Relations2d.AddFix"
2730: profile3.Relations2d.AddFix(line6)
2731: stepName = "profile3.Dimensions.Constraint"
2732: profile3.Dimensions.Constraint = False
2733: stepName = "profile3.Dimensions.AddLength"
2734: dimension8 = profile3.Dimensions.AddLength(line4)
2735: stepName = "profile3.Dimensions.AddLength"
2736: dimension9 = profile3.Dimensions.AddLength(line5)
2737: stepName = "profile3.End"
2738: validation10 = profile3.[End](12)
2739: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2740: stepName = "profile3.Visible"
2741: profile3.Visible = False
2742: stepName = "profile3.Lines2d.AddBy2Points"
2743: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
2744: stepName = "profile3.SetAxisOfRevolution"
2745: axis12 = profile3.SetAxisOfRevolution(axisline11)
2746: stepName = "helpers.BodyVolume"
2747: volume13 = BodyVolume(doc)
2748: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
2749: array4 = TypedArray("Profile", New Object() {profile3})
2750: model = doc.Models.AddFiniteRevolvedProtrusion(1, array4, axis12, 2, 4.71238898038469)
2751: stepName = "helpers.CheckFeature"
2752: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
2753: stepName = "model.RevolvedProtrusions.Item"
2754: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P03a"
2756: stepName = "helpers.BasePlane"
2757: plane1 = BasePlane(doc, "XY")
2758: stepName = "doc.ProfileSets.Add"
2759: ps2 = doc.ProfileSets.Add()
2760: stepName = "ps2.Profiles.Add"
2761: profile3 = ps2.Profiles.Add(plane1)
2762: stepName = "profile3.Lines2d.AddBy2Points"
2763: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2764: stepName = "profile3.Lines2d.AddBy2Points"
2765: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2766: stepName = "profile3.Lines2d.AddBy2Points"
2767: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2768: stepName = "profile3.Lines2d.AddBy2Points"
2769: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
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
2793: stepName = "helpers.BodyVolume"
2794: volume11 = BodyVolume(doc)
2795: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2796: array5 = TypedArray("Profile", New Object() {profile3})
2797: model = doc.Models.AddFiniteExtrudedProtrusion(1, array5, PlaneSide(plane1, 2, 2), 0.01)
2798: stepName = "helpers.CheckFeature"
2799: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2800: stepName = "model.ExtrudedProtrusions.Item"
2801: feature12 = model.ExtrudedProtrusions.Item(1)
2802: stepName = "helpers.FaceAt"
2803: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
2804: stepName = "doc.RefPlanes.AddParallelByDistance"
2805: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2806: stepName = "doc.ProfileSets.Add"
2807: ps15 = doc.ProfileSets.Add()
2808: stepName = "ps15.Profiles.Add"
2809: profile16 = ps15.Profiles.Add(plane14)
2810: stepName = "profile16.Holes2d.Add"
2811: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
2812: stepName = "profile16.End"
2813: validation18 = profile16.[End](1)
2814: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
2815: stepName = "profile16.Visible"
2816: profile16.Visible = False
2817: stepName = "doc.HoleDataCollection.Add"
2818: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
2819: stepName = "helpers.BodyVolume"
2820: volume21 = BodyVolume(doc)
2821: stepName = "model.Holes.AddThroughAll"
2822: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
2823: stepName = "helpers.CheckFeature"
2824: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P03b"
2826: stepName = "helpers.BasePlane"
2827: plane1 = BasePlane(doc, "XY")
2828: stepName = "doc.ProfileSets.Add"
2829: ps2 = doc.ProfileSets.Add()
2830: stepName = "ps2.Profiles.Add"
2831: profile3 = ps2.Profiles.Add(plane1)
2832: stepName = "profile3.Lines2d.AddBy2Points"
2833: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2834: stepName = "profile3.Lines2d.AddBy2Points"
2835: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2836: stepName = "profile3.Lines2d.AddBy2Points"
2837: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2838: stepName = "profile3.Lines2d.AddBy2Points"
2839: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2840: stepName = "profile3.Relations2d.AddKeypoint"
2841: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2842: stepName = "profile3.Relations2d.AddKeypoint"
2843: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2844: stepName = "profile3.Relations2d.AddKeypoint"
2845: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2846: stepName = "profile3.Relations2d.AddKeypoint"
2847: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2848: stepName = "profile3.Relations2d.AddFix"
2849: profile3.Relations2d.AddFix(line4)
2850: stepName = "profile3.Relations2d.AddFix"
2851: profile3.Relations2d.AddFix(line6)
2852: stepName = "profile3.Dimensions.Constraint"
2853: profile3.Dimensions.Constraint = False
2854: stepName = "profile3.Dimensions.AddLength"
2855: dimension8 = profile3.Dimensions.AddLength(line4)
2856: stepName = "profile3.Dimensions.AddLength"
2857: dimension9 = profile3.Dimensions.AddLength(line5)
2858: stepName = "profile3.End"
2859: validation10 = profile3.[End](12)
2860: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2861: stepName = "profile3.Visible"
2862: profile3.Visible = False
2863: stepName = "helpers.BodyVolume"
2864: volume11 = BodyVolume(doc)
2865: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2866: array6 = TypedArray("Profile", New Object() {profile3})
2867: model = doc.Models.AddFiniteExtrudedProtrusion(1, array6, PlaneSide(plane1, 2, 2), 0.01)
2868: stepName = "helpers.CheckFeature"
2869: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2870: stepName = "model.ExtrudedProtrusions.Item"
2871: feature12 = model.ExtrudedProtrusions.Item(1)
2872: stepName = "helpers.FaceAt"
2873: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
2874: stepName = "doc.RefPlanes.AddParallelByDistance"
2875: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2876: stepName = "doc.ProfileSets.Add"
2877: ps15 = doc.ProfileSets.Add()
2878: stepName = "ps15.Profiles.Add"
2879: profile16 = ps15.Profiles.Add(plane14)
2880: stepName = "profile16.Holes2d.Add"
2881: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
2882: stepName = "profile16.End"
2883: validation18 = profile16.[End](1)
2884: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
2885: stepName = "profile16.Visible"
2886: profile16.Visible = False
2887: stepName = "doc.HoleDataCollection.Add"
2888: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igCounterboreHole"), 0.005, 0.009, 0.003, 0.0, 0.0, 0)
2889: stepName = "helpers.BodyVolume"
2890: volume21 = BodyVolume(doc)
2891: stepName = "model.Holes.AddThroughAll"
2892: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
2893: stepName = "helpers.CheckFeature"
2894: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P04a"
2896: stepName = "helpers.BasePlane"
2897: plane1 = BasePlane(doc, "XY")
2898: stepName = "doc.ProfileSets.Add"
2899: ps2 = doc.ProfileSets.Add()
2900: stepName = "ps2.Profiles.Add"
2901: profile3 = ps2.Profiles.Add(plane1)
2902: stepName = "profile3.Lines2d.AddBy2Points"
2903: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2904: stepName = "profile3.Lines2d.AddBy2Points"
2905: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2906: stepName = "profile3.Lines2d.AddBy2Points"
2907: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2908: stepName = "profile3.Lines2d.AddBy2Points"
2909: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2910: stepName = "profile3.Relations2d.AddKeypoint"
2911: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2912: stepName = "profile3.Relations2d.AddKeypoint"
2913: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2914: stepName = "profile3.Relations2d.AddKeypoint"
2915: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2916: stepName = "profile3.Relations2d.AddKeypoint"
2917: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2918: stepName = "profile3.Relations2d.AddFix"
2919: profile3.Relations2d.AddFix(line4)
2920: stepName = "profile3.Relations2d.AddFix"
2921: profile3.Relations2d.AddFix(line6)
2922: stepName = "profile3.Dimensions.Constraint"
2923: profile3.Dimensions.Constraint = False
2924: stepName = "profile3.Dimensions.AddLength"
2925: dimension8 = profile3.Dimensions.AddLength(line4)
2926: stepName = "profile3.Dimensions.AddLength"
2927: dimension9 = profile3.Dimensions.AddLength(line5)
2928: stepName = "profile3.End"
2929: validation10 = profile3.[End](12)
2930: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2931: stepName = "profile3.Visible"
2932: profile3.Visible = False
2933: stepName = "helpers.BodyVolume"
2934: volume11 = BodyVolume(doc)
2935: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2936: array7 = TypedArray("Profile", New Object() {profile3})
2937: model = doc.Models.AddFiniteExtrudedProtrusion(1, array7, PlaneSide(plane1, 2, 2), 0.01)
2938: stepName = "helpers.CheckFeature"
2939: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2940: stepName = "model.ExtrudedProtrusions.Item"
2941: feature12 = model.ExtrudedProtrusions.Item(1)
2942: stepName = "helpers.EdgeAt"
2943: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
2944: stepName = "helpers.BodyVolume"
2945: volume15 = BodyVolume(doc)
2946: stepName = "model.Rounds.Add"
2947: array8 = TypedArray("Edge", New Object() {edge13})
2948: array9 = TypedArray("Double", New Object() {0.002})
2949: round14 = model.Rounds.Add(1, array8, array9)
2950: stepName = "helpers.CheckFeature"
2951: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04b"
2953: stepName = "helpers.BasePlane"
2954: plane1 = BasePlane(doc, "XY")
2955: stepName = "doc.ProfileSets.Add"
2956: ps2 = doc.ProfileSets.Add()
2957: stepName = "ps2.Profiles.Add"
2958: profile3 = ps2.Profiles.Add(plane1)
2959: stepName = "profile3.Lines2d.AddBy2Points"
2960: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2961: stepName = "profile3.Lines2d.AddBy2Points"
2962: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2963: stepName = "profile3.Lines2d.AddBy2Points"
2964: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2965: stepName = "profile3.Lines2d.AddBy2Points"
2966: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2967: stepName = "profile3.Relations2d.AddKeypoint"
2968: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2969: stepName = "profile3.Relations2d.AddKeypoint"
2970: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2971: stepName = "profile3.Relations2d.AddKeypoint"
2972: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2973: stepName = "profile3.Relations2d.AddKeypoint"
2974: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2975: stepName = "profile3.Relations2d.AddFix"
2976: profile3.Relations2d.AddFix(line4)
2977: stepName = "profile3.Relations2d.AddFix"
2978: profile3.Relations2d.AddFix(line6)
2979: stepName = "profile3.Dimensions.Constraint"
2980: profile3.Dimensions.Constraint = False
2981: stepName = "profile3.Dimensions.AddLength"
2982: dimension8 = profile3.Dimensions.AddLength(line4)
2983: stepName = "profile3.Dimensions.AddLength"
2984: dimension9 = profile3.Dimensions.AddLength(line5)
2985: stepName = "profile3.End"
2986: validation10 = profile3.[End](12)
2987: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2988: stepName = "profile3.Visible"
2989: profile3.Visible = False
2990: stepName = "helpers.BodyVolume"
2991: volume11 = BodyVolume(doc)
2992: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2993: array10 = TypedArray("Profile", New Object() {profile3})
2994: model = doc.Models.AddFiniteExtrudedProtrusion(1, array10, PlaneSide(plane1, 2, 2), 0.01)
2995: stepName = "helpers.CheckFeature"
2996: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2997: stepName = "model.ExtrudedProtrusions.Item"
2998: feature12 = model.ExtrudedProtrusions.Item(1)
2999: stepName = "helpers.EdgeAt"
3000: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3001: stepName = "helpers.BodyVolume"
3002: volume15 = BodyVolume(doc)
3003: stepName = "model.Rounds.Add"
3004: array11 = TypedArray("Edge", New Object() {edge13})
3005: array12 = TypedArray("Double", New Object() {0.003})
3006: round14 = model.Rounds.Add(1, array11, array12)
3007: stepName = "helpers.CheckFeature"
3008: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04c"
3010: stepName = "helpers.BasePlane"
3011: plane1 = BasePlane(doc, "XY")
3012: stepName = "doc.ProfileSets.Add"
3013: ps2 = doc.ProfileSets.Add()
3014: stepName = "ps2.Profiles.Add"
3015: profile3 = ps2.Profiles.Add(plane1)
3016: stepName = "profile3.Lines2d.AddBy2Points"
3017: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3018: stepName = "profile3.Lines2d.AddBy2Points"
3019: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3020: stepName = "profile3.Lines2d.AddBy2Points"
3021: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3022: stepName = "profile3.Lines2d.AddBy2Points"
3023: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3024: stepName = "profile3.Relations2d.AddKeypoint"
3025: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3026: stepName = "profile3.Relations2d.AddKeypoint"
3027: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3028: stepName = "profile3.Relations2d.AddKeypoint"
3029: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3030: stepName = "profile3.Relations2d.AddKeypoint"
3031: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3032: stepName = "profile3.Relations2d.AddFix"
3033: profile3.Relations2d.AddFix(line4)
3034: stepName = "profile3.Relations2d.AddFix"
3035: profile3.Relations2d.AddFix(line6)
3036: stepName = "profile3.Dimensions.Constraint"
3037: profile3.Dimensions.Constraint = False
3038: stepName = "profile3.Dimensions.AddLength"
3039: dimension8 = profile3.Dimensions.AddLength(line4)
3040: stepName = "profile3.Dimensions.AddLength"
3041: dimension9 = profile3.Dimensions.AddLength(line5)
3042: stepName = "profile3.End"
3043: validation10 = profile3.[End](12)
3044: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3045: stepName = "profile3.Visible"
3046: profile3.Visible = False
3047: stepName = "helpers.BodyVolume"
3048: volume11 = BodyVolume(doc)
3049: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3050: array13 = TypedArray("Profile", New Object() {profile3})
3051: model = doc.Models.AddFiniteExtrudedProtrusion(1, array13, PlaneSide(plane1, 2, 2), 0.01)
3052: stepName = "helpers.CheckFeature"
3053: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3054: stepName = "model.ExtrudedProtrusions.Item"
3055: feature12 = model.ExtrudedProtrusions.Item(1)
3056: stepName = "helpers.EdgeAt"
3057: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3058: stepName = "helpers.EdgeAt"
3059: edge14 = EdgeAt(model, -0.01, 0.015, 0.005, 2)
3060: stepName = "helpers.BodyVolume"
3061: volume16 = BodyVolume(doc)
3062: stepName = "model.Rounds.Add"
3063: array14 = TypedArray("Edge", New Object() {edge13, edge14})
3064: array15 = TypedArray("Double", New Object() {0.002, 0.002})
3065: round15 = model.Rounds.Add(2, array14, array15)
3066: stepName = "helpers.CheckFeature"
3067: CheckFeature(doc, round15, volume16, "change", "model.Rounds.Add", False)
            Case "P04d"
3069: stepName = "helpers.BasePlane"
3070: plane1 = BasePlane(doc, "XY")
3071: stepName = "doc.ProfileSets.Add"
3072: ps2 = doc.ProfileSets.Add()
3073: stepName = "ps2.Profiles.Add"
3074: profile3 = ps2.Profiles.Add(plane1)
3075: stepName = "profile3.Lines2d.AddBy2Points"
3076: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3077: stepName = "profile3.Lines2d.AddBy2Points"
3078: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3079: stepName = "profile3.Lines2d.AddBy2Points"
3080: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3081: stepName = "profile3.Lines2d.AddBy2Points"
3082: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3083: stepName = "profile3.Relations2d.AddKeypoint"
3084: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3085: stepName = "profile3.Relations2d.AddKeypoint"
3086: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3087: stepName = "profile3.Relations2d.AddKeypoint"
3088: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3089: stepName = "profile3.Relations2d.AddKeypoint"
3090: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3091: stepName = "profile3.Relations2d.AddFix"
3092: profile3.Relations2d.AddFix(line4)
3093: stepName = "profile3.Relations2d.AddFix"
3094: profile3.Relations2d.AddFix(line6)
3095: stepName = "profile3.Dimensions.Constraint"
3096: profile3.Dimensions.Constraint = False
3097: stepName = "profile3.Dimensions.AddLength"
3098: dimension8 = profile3.Dimensions.AddLength(line4)
3099: stepName = "profile3.Dimensions.AddLength"
3100: dimension9 = profile3.Dimensions.AddLength(line5)
3101: stepName = "profile3.End"
3102: validation10 = profile3.[End](12)
3103: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3104: stepName = "profile3.Visible"
3105: profile3.Visible = False
3106: stepName = "helpers.BodyVolume"
3107: volume11 = BodyVolume(doc)
3108: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3109: array16 = TypedArray("Profile", New Object() {profile3})
3110: model = doc.Models.AddFiniteExtrudedProtrusion(1, array16, PlaneSide(plane1, 2, 2), 0.01)
3111: stepName = "helpers.CheckFeature"
3112: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3113: stepName = "model.ExtrudedProtrusions.Item"
3114: feature12 = model.ExtrudedProtrusions.Item(1)
3115: stepName = "helpers.EdgeAt"
3116: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3117: stepName = "helpers.VertexAt"
3118: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
3119: stepName = "helpers.VertexAt"
3120: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
3121: stepName = "helpers.BodyVolume"
3122: volume17 = BodyVolume(doc)
3123: stepName = "model.Rounds.AddVariable"
3124: array17 = TypedArray("Edge", New Object() {edge13})
3125: array18 = TypedArray("Vertex", New Object() {vertex14, vertex15})
3126: array19 = TypedArray("Double", New Object() {0.001, 0.003})
3127: round16 = model.Rounds.AddVariable(1, array17, 2, array18, array19)
3128: stepName = "helpers.CheckFeature"
3129: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P04e"
3131: stepName = "helpers.BasePlane"
3132: plane1 = BasePlane(doc, "XY")
3133: stepName = "doc.ProfileSets.Add"
3134: ps2 = doc.ProfileSets.Add()
3135: stepName = "ps2.Profiles.Add"
3136: profile3 = ps2.Profiles.Add(plane1)
3137: stepName = "profile3.Lines2d.AddBy2Points"
3138: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3139: stepName = "profile3.Lines2d.AddBy2Points"
3140: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3141: stepName = "profile3.Lines2d.AddBy2Points"
3142: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3143: stepName = "profile3.Lines2d.AddBy2Points"
3144: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3145: stepName = "profile3.Relations2d.AddKeypoint"
3146: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3147: stepName = "profile3.Relations2d.AddKeypoint"
3148: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3149: stepName = "profile3.Relations2d.AddKeypoint"
3150: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3151: stepName = "profile3.Relations2d.AddKeypoint"
3152: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3153: stepName = "profile3.Relations2d.AddFix"
3154: profile3.Relations2d.AddFix(line4)
3155: stepName = "profile3.Relations2d.AddFix"
3156: profile3.Relations2d.AddFix(line6)
3157: stepName = "profile3.Dimensions.Constraint"
3158: profile3.Dimensions.Constraint = False
3159: stepName = "profile3.Dimensions.AddLength"
3160: dimension8 = profile3.Dimensions.AddLength(line4)
3161: stepName = "profile3.Dimensions.AddLength"
3162: dimension9 = profile3.Dimensions.AddLength(line5)
3163: stepName = "profile3.End"
3164: validation10 = profile3.[End](12)
3165: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3166: stepName = "profile3.Visible"
3167: profile3.Visible = False
3168: stepName = "helpers.BodyVolume"
3169: volume11 = BodyVolume(doc)
3170: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3171: array20 = TypedArray("Profile", New Object() {profile3})
3172: model = doc.Models.AddFiniteExtrudedProtrusion(1, array20, PlaneSide(plane1, 2, 2), 0.01)
3173: stepName = "helpers.CheckFeature"
3174: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3175: stepName = "model.ExtrudedProtrusions.Item"
3176: feature12 = model.ExtrudedProtrusions.Item(1)
3177: stepName = "helpers.EdgeAt"
3178: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
3179: stepName = "helpers.VertexAt"
3180: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
3181: stepName = "helpers.VertexAt"
3182: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
3183: stepName = "helpers.BodyVolume"
3184: volume17 = BodyVolume(doc)
3185: stepName = "model.Rounds.AddVariable"
3186: array21 = TypedArray("Edge", New Object() {edge13})
3187: array22 = TypedArray("Vertex", New Object() {vertex14, vertex15})
3188: array23 = TypedArray("Double", New Object() {0.003, 0.001})
3189: round16 = model.Rounds.AddVariable(1, array21, 2, array22, array23)
3190: stepName = "helpers.CheckFeature"
3191: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P05a"
3193: stepName = "helpers.BasePlane"
3194: plane1 = BasePlane(doc, "XY")
3195: stepName = "doc.ProfileSets.Add"
3196: ps2 = doc.ProfileSets.Add()
3197: stepName = "ps2.Profiles.Add"
3198: profile3 = ps2.Profiles.Add(plane1)
3199: stepName = "profile3.Lines2d.AddBy2Points"
3200: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3201: stepName = "profile3.Lines2d.AddBy2Points"
3202: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3203: stepName = "profile3.Lines2d.AddBy2Points"
3204: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3205: stepName = "profile3.Lines2d.AddBy2Points"
3206: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3207: stepName = "profile3.Relations2d.AddKeypoint"
3208: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3209: stepName = "profile3.Relations2d.AddKeypoint"
3210: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3211: stepName = "profile3.Relations2d.AddKeypoint"
3212: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3213: stepName = "profile3.Relations2d.AddKeypoint"
3214: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3215: stepName = "profile3.Relations2d.AddFix"
3216: profile3.Relations2d.AddFix(line4)
3217: stepName = "profile3.Relations2d.AddFix"
3218: profile3.Relations2d.AddFix(line6)
3219: stepName = "profile3.Dimensions.Constraint"
3220: profile3.Dimensions.Constraint = False
3221: stepName = "profile3.Dimensions.AddLength"
3222: dimension8 = profile3.Dimensions.AddLength(line4)
3223: stepName = "profile3.Dimensions.AddLength"
3224: dimension9 = profile3.Dimensions.AddLength(line5)
3225: stepName = "profile3.End"
3226: validation10 = profile3.[End](12)
3227: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3228: stepName = "profile3.Visible"
3229: profile3.Visible = False
3230: stepName = "helpers.BodyVolume"
3231: volume11 = BodyVolume(doc)
3232: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3233: array24 = TypedArray("Profile", New Object() {profile3})
3234: model = doc.Models.AddFiniteExtrudedProtrusion(1, array24, PlaneSide(plane1, 2, 2), 0.01)
3235: stepName = "helpers.CheckFeature"
3236: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3237: stepName = "model.ExtrudedProtrusions.Item"
3238: feature12 = model.ExtrudedProtrusions.Item(1)
3239: stepName = "helpers.EdgeAt"
3240: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
3241: stepName = "helpers.BodyVolume"
3242: volume15 = BodyVolume(doc)
3243: stepName = "model.Chamfers.AddEqualSetback"
3244: array25 = TypedArray("Edge", New Object() {edge13})
3245: chamfer14 = model.Chamfers.AddEqualSetback(1, array25, 0.001)
3246: stepName = "helpers.CheckFeature"
3247: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05b"
3249: stepName = "helpers.BasePlane"
3250: plane1 = BasePlane(doc, "XY")
3251: stepName = "doc.ProfileSets.Add"
3252: ps2 = doc.ProfileSets.Add()
3253: stepName = "ps2.Profiles.Add"
3254: profile3 = ps2.Profiles.Add(plane1)
3255: stepName = "profile3.Lines2d.AddBy2Points"
3256: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3257: stepName = "profile3.Lines2d.AddBy2Points"
3258: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3259: stepName = "profile3.Lines2d.AddBy2Points"
3260: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3261: stepName = "profile3.Lines2d.AddBy2Points"
3262: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3263: stepName = "profile3.Relations2d.AddKeypoint"
3264: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3265: stepName = "profile3.Relations2d.AddKeypoint"
3266: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3267: stepName = "profile3.Relations2d.AddKeypoint"
3268: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3269: stepName = "profile3.Relations2d.AddKeypoint"
3270: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3271: stepName = "profile3.Relations2d.AddFix"
3272: profile3.Relations2d.AddFix(line4)
3273: stepName = "profile3.Relations2d.AddFix"
3274: profile3.Relations2d.AddFix(line6)
3275: stepName = "profile3.Dimensions.Constraint"
3276: profile3.Dimensions.Constraint = False
3277: stepName = "profile3.Dimensions.AddLength"
3278: dimension8 = profile3.Dimensions.AddLength(line4)
3279: stepName = "profile3.Dimensions.AddLength"
3280: dimension9 = profile3.Dimensions.AddLength(line5)
3281: stepName = "profile3.End"
3282: validation10 = profile3.[End](12)
3283: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3284: stepName = "profile3.Visible"
3285: profile3.Visible = False
3286: stepName = "helpers.BodyVolume"
3287: volume11 = BodyVolume(doc)
3288: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3289: array26 = TypedArray("Profile", New Object() {profile3})
3290: model = doc.Models.AddFiniteExtrudedProtrusion(1, array26, PlaneSide(plane1, 2, 2), 0.01)
3291: stepName = "helpers.CheckFeature"
3292: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3293: stepName = "model.ExtrudedProtrusions.Item"
3294: feature12 = model.ExtrudedProtrusions.Item(1)
3295: stepName = "helpers.EdgeAt"
3296: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
3297: stepName = "helpers.BodyVolume"
3298: volume15 = BodyVolume(doc)
3299: stepName = "model.Chamfers.AddEqualSetback"
3300: array27 = TypedArray("Edge", New Object() {edge13})
3301: chamfer14 = model.Chamfers.AddEqualSetback(1, array27, 0.0015)
3302: stepName = "helpers.CheckFeature"
3303: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05c"
3305: stepName = "helpers.BasePlane"
3306: plane1 = BasePlane(doc, "XY")
3307: stepName = "doc.ProfileSets.Add"
3308: ps2 = doc.ProfileSets.Add()
3309: stepName = "ps2.Profiles.Add"
3310: profile3 = ps2.Profiles.Add(plane1)
3311: stepName = "profile3.Lines2d.AddBy2Points"
3312: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3313: stepName = "profile3.Lines2d.AddBy2Points"
3314: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3315: stepName = "profile3.Lines2d.AddBy2Points"
3316: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3317: stepName = "profile3.Lines2d.AddBy2Points"
3318: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3319: stepName = "profile3.Relations2d.AddKeypoint"
3320: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3321: stepName = "profile3.Relations2d.AddKeypoint"
3322: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3323: stepName = "profile3.Relations2d.AddKeypoint"
3324: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3325: stepName = "profile3.Relations2d.AddKeypoint"
3326: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3327: stepName = "profile3.Relations2d.AddFix"
3328: profile3.Relations2d.AddFix(line4)
3329: stepName = "profile3.Relations2d.AddFix"
3330: profile3.Relations2d.AddFix(line6)
3331: stepName = "profile3.Dimensions.Constraint"
3332: profile3.Dimensions.Constraint = False
3333: stepName = "profile3.Dimensions.AddLength"
3334: dimension8 = profile3.Dimensions.AddLength(line4)
3335: stepName = "profile3.Dimensions.AddLength"
3336: dimension9 = profile3.Dimensions.AddLength(line5)
3337: stepName = "profile3.End"
3338: validation10 = profile3.[End](12)
3339: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3340: stepName = "profile3.Visible"
3341: profile3.Visible = False
3342: stepName = "helpers.BodyVolume"
3343: volume11 = BodyVolume(doc)
3344: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3345: array28 = TypedArray("Profile", New Object() {profile3})
3346: model = doc.Models.AddFiniteExtrudedProtrusion(1, array28, PlaneSide(plane1, 2, 2), 0.01)
3347: stepName = "helpers.CheckFeature"
3348: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3349: stepName = "model.ExtrudedProtrusions.Item"
3350: feature12 = model.ExtrudedProtrusions.Item(1)
3351: stepName = "helpers.EdgeAt"
3352: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
3353: stepName = "helpers.ChamferFace"
3354: face14 = ChamferFace(model, edge13, False)
3355: stepName = "helpers.BodyVolume"
3356: volume16 = BodyVolume(doc)
3357: stepName = "model.Chamfers.AddUnequalSetback"
3358: array29 = TypedArray("Edge", New Object() {edge13})
3359: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array29, 0.001, 0.002)
3360: stepName = "helpers.CheckFeature"
3361: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05d"
3363: stepName = "helpers.BasePlane"
3364: plane1 = BasePlane(doc, "XY")
3365: stepName = "doc.ProfileSets.Add"
3366: ps2 = doc.ProfileSets.Add()
3367: stepName = "ps2.Profiles.Add"
3368: profile3 = ps2.Profiles.Add(plane1)
3369: stepName = "profile3.Lines2d.AddBy2Points"
3370: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3371: stepName = "profile3.Lines2d.AddBy2Points"
3372: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3373: stepName = "profile3.Lines2d.AddBy2Points"
3374: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3375: stepName = "profile3.Lines2d.AddBy2Points"
3376: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3377: stepName = "profile3.Relations2d.AddKeypoint"
3378: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3379: stepName = "profile3.Relations2d.AddKeypoint"
3380: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3381: stepName = "profile3.Relations2d.AddKeypoint"
3382: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3383: stepName = "profile3.Relations2d.AddKeypoint"
3384: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3385: stepName = "profile3.Relations2d.AddFix"
3386: profile3.Relations2d.AddFix(line4)
3387: stepName = "profile3.Relations2d.AddFix"
3388: profile3.Relations2d.AddFix(line6)
3389: stepName = "profile3.Dimensions.Constraint"
3390: profile3.Dimensions.Constraint = False
3391: stepName = "profile3.Dimensions.AddLength"
3392: dimension8 = profile3.Dimensions.AddLength(line4)
3393: stepName = "profile3.Dimensions.AddLength"
3394: dimension9 = profile3.Dimensions.AddLength(line5)
3395: stepName = "profile3.End"
3396: validation10 = profile3.[End](12)
3397: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3398: stepName = "profile3.Visible"
3399: profile3.Visible = False
3400: stepName = "helpers.BodyVolume"
3401: volume11 = BodyVolume(doc)
3402: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3403: array30 = TypedArray("Profile", New Object() {profile3})
3404: model = doc.Models.AddFiniteExtrudedProtrusion(1, array30, PlaneSide(plane1, 2, 2), 0.01)
3405: stepName = "helpers.CheckFeature"
3406: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3407: stepName = "model.ExtrudedProtrusions.Item"
3408: feature12 = model.ExtrudedProtrusions.Item(1)
3409: stepName = "helpers.EdgeAt"
3410: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
3411: stepName = "helpers.ChamferFace"
3412: face14 = ChamferFace(model, edge13, True)
3413: stepName = "helpers.BodyVolume"
3414: volume16 = BodyVolume(doc)
3415: stepName = "model.Chamfers.AddUnequalSetback"
3416: array31 = TypedArray("Edge", New Object() {edge13})
3417: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array31, 0.001, 0.002)
3418: stepName = "helpers.CheckFeature"
3419: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05e"
3421: stepName = "helpers.BasePlane"
3422: plane1 = BasePlane(doc, "XY")
3423: stepName = "doc.ProfileSets.Add"
3424: ps2 = doc.ProfileSets.Add()
3425: stepName = "ps2.Profiles.Add"
3426: profile3 = ps2.Profiles.Add(plane1)
3427: stepName = "profile3.Lines2d.AddBy2Points"
3428: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3429: stepName = "profile3.Lines2d.AddBy2Points"
3430: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3431: stepName = "profile3.Lines2d.AddBy2Points"
3432: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3433: stepName = "profile3.Lines2d.AddBy2Points"
3434: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3435: stepName = "profile3.Relations2d.AddKeypoint"
3436: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3437: stepName = "profile3.Relations2d.AddKeypoint"
3438: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3439: stepName = "profile3.Relations2d.AddKeypoint"
3440: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3441: stepName = "profile3.Relations2d.AddKeypoint"
3442: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3443: stepName = "profile3.Relations2d.AddFix"
3444: profile3.Relations2d.AddFix(line4)
3445: stepName = "profile3.Relations2d.AddFix"
3446: profile3.Relations2d.AddFix(line6)
3447: stepName = "profile3.Dimensions.Constraint"
3448: profile3.Dimensions.Constraint = False
3449: stepName = "profile3.Dimensions.AddLength"
3450: dimension8 = profile3.Dimensions.AddLength(line4)
3451: stepName = "profile3.Dimensions.AddLength"
3452: dimension9 = profile3.Dimensions.AddLength(line5)
3453: stepName = "profile3.End"
3454: validation10 = profile3.[End](12)
3455: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3456: stepName = "profile3.Visible"
3457: profile3.Visible = False
3458: stepName = "helpers.BodyVolume"
3459: volume11 = BodyVolume(doc)
3460: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3461: array32 = TypedArray("Profile", New Object() {profile3})
3462: model = doc.Models.AddFiniteExtrudedProtrusion(1, array32, PlaneSide(plane1, 2, 2), 0.01)
3463: stepName = "helpers.CheckFeature"
3464: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3465: stepName = "model.ExtrudedProtrusions.Item"
3466: feature12 = model.ExtrudedProtrusions.Item(1)
3467: stepName = "helpers.EdgeAt"
3468: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
3469: stepName = "helpers.FaceAt"
3470: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
3471: stepName = "helpers.BodyVolume"
3472: volume16 = BodyVolume(doc)
3473: stepName = "model.Chamfers.AddSetbackAngle"
3474: array33 = TypedArray("Edge", New Object() {edge13})
3475: chamfer15 = model.Chamfers.AddSetbackAngle(face14, 1, array33, 0.002, 0.5235987755982988)
3476: stepName = "helpers.CheckFeature"
3477: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P05f"
3479: stepName = "helpers.BasePlane"
3480: plane1 = BasePlane(doc, "XY")
3481: stepName = "doc.ProfileSets.Add"
3482: ps2 = doc.ProfileSets.Add()
3483: stepName = "ps2.Profiles.Add"
3484: profile3 = ps2.Profiles.Add(plane1)
3485: stepName = "profile3.Lines2d.AddBy2Points"
3486: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3487: stepName = "profile3.Lines2d.AddBy2Points"
3488: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3489: stepName = "profile3.Lines2d.AddBy2Points"
3490: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3491: stepName = "profile3.Lines2d.AddBy2Points"
3492: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3493: stepName = "profile3.Relations2d.AddKeypoint"
3494: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3495: stepName = "profile3.Relations2d.AddKeypoint"
3496: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3497: stepName = "profile3.Relations2d.AddKeypoint"
3498: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3499: stepName = "profile3.Relations2d.AddKeypoint"
3500: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3501: stepName = "profile3.Relations2d.AddFix"
3502: profile3.Relations2d.AddFix(line4)
3503: stepName = "profile3.Relations2d.AddFix"
3504: profile3.Relations2d.AddFix(line6)
3505: stepName = "profile3.Dimensions.Constraint"
3506: profile3.Dimensions.Constraint = False
3507: stepName = "profile3.Dimensions.AddLength"
3508: dimension8 = profile3.Dimensions.AddLength(line4)
3509: stepName = "profile3.Dimensions.AddLength"
3510: dimension9 = profile3.Dimensions.AddLength(line5)
3511: stepName = "profile3.End"
3512: validation10 = profile3.[End](12)
3513: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3514: stepName = "profile3.Visible"
3515: profile3.Visible = False
3516: stepName = "helpers.BodyVolume"
3517: volume11 = BodyVolume(doc)
3518: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3519: array34 = TypedArray("Profile", New Object() {profile3})
3520: model = doc.Models.AddFiniteExtrudedProtrusion(1, array34, PlaneSide(plane1, 2, 2), 0.01)
3521: stepName = "helpers.CheckFeature"
3522: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3523: stepName = "model.ExtrudedProtrusions.Item"
3524: feature12 = model.ExtrudedProtrusions.Item(1)
3525: stepName = "helpers.EdgeAt"
3526: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
3527: stepName = "helpers.FaceAt"
3528: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
3529: stepName = "helpers.OtherFace"
3530: face15 = OtherFace(model, edge13, face14)
3531: stepName = "helpers.BodyVolume"
3532: volume17 = BodyVolume(doc)
3533: stepName = "model.Chamfers.AddSetbackAngle"
3534: array35 = TypedArray("Edge", New Object() {edge13})
3535: chamfer16 = model.Chamfers.AddSetbackAngle(face15, 1, array35, 0.002, 0.5235987755982988)
3536: stepName = "helpers.CheckFeature"
3537: CheckFeature(doc, chamfer16, volume17, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P06a"
3539: stepName = "helpers.BasePlane"
3540: plane1 = BasePlane(doc, "XY")
3541: stepName = "doc.ProfileSets.Add"
3542: ps2 = doc.ProfileSets.Add()
3543: stepName = "ps2.Profiles.Add"
3544: profile3 = ps2.Profiles.Add(plane1)
3545: stepName = "profile3.Lines2d.AddBy2Points"
3546: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3547: stepName = "profile3.Lines2d.AddBy2Points"
3548: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3549: stepName = "profile3.Lines2d.AddBy2Points"
3550: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3551: stepName = "profile3.Lines2d.AddBy2Points"
3552: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3553: stepName = "profile3.Relations2d.AddKeypoint"
3554: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3555: stepName = "profile3.Relations2d.AddKeypoint"
3556: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3557: stepName = "profile3.Relations2d.AddKeypoint"
3558: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3559: stepName = "profile3.Relations2d.AddKeypoint"
3560: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3561: stepName = "profile3.Relations2d.AddFix"
3562: profile3.Relations2d.AddFix(line4)
3563: stepName = "profile3.Relations2d.AddFix"
3564: profile3.Relations2d.AddFix(line6)
3565: stepName = "profile3.Dimensions.Constraint"
3566: profile3.Dimensions.Constraint = False
3567: stepName = "profile3.Dimensions.AddLength"
3568: dimension8 = profile3.Dimensions.AddLength(line4)
3569: stepName = "profile3.Dimensions.AddLength"
3570: dimension9 = profile3.Dimensions.AddLength(line5)
3571: stepName = "profile3.End"
3572: validation10 = profile3.[End](12)
3573: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3574: stepName = "profile3.Visible"
3575: profile3.Visible = False
3576: stepName = "helpers.BodyVolume"
3577: volume11 = BodyVolume(doc)
3578: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3579: array36 = TypedArray("Profile", New Object() {profile3})
3580: model = doc.Models.AddFiniteExtrudedProtrusion(1, array36, PlaneSide(plane1, 2, 2), 0.01)
3581: stepName = "helpers.CheckFeature"
3582: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3583: stepName = "model.ExtrudedProtrusions.Item"
3584: feature12 = model.ExtrudedProtrusions.Item(1)
3585: stepName = "helpers.FaceAt"
3586: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
3587: stepName = "helpers.BodyVolume"
3588: volume15 = BodyVolume(doc)
3589: stepName = "model.Thinwalls.Add"
3590: array37 = TypedArray("Face", New Object() {face14})
3591: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.0015, array37)
3592: stepName = "helpers.CheckFeature"
3593: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P06b"
3595: stepName = "helpers.BasePlane"
3596: plane1 = BasePlane(doc, "XY")
3597: stepName = "doc.ProfileSets.Add"
3598: ps2 = doc.ProfileSets.Add()
3599: stepName = "ps2.Profiles.Add"
3600: profile3 = ps2.Profiles.Add(plane1)
3601: stepName = "profile3.Lines2d.AddBy2Points"
3602: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3603: stepName = "profile3.Lines2d.AddBy2Points"
3604: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3605: stepName = "profile3.Lines2d.AddBy2Points"
3606: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3607: stepName = "profile3.Lines2d.AddBy2Points"
3608: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3609: stepName = "profile3.Relations2d.AddKeypoint"
3610: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3611: stepName = "profile3.Relations2d.AddKeypoint"
3612: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3613: stepName = "profile3.Relations2d.AddKeypoint"
3614: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3615: stepName = "profile3.Relations2d.AddKeypoint"
3616: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3617: stepName = "profile3.Relations2d.AddFix"
3618: profile3.Relations2d.AddFix(line4)
3619: stepName = "profile3.Relations2d.AddFix"
3620: profile3.Relations2d.AddFix(line6)
3621: stepName = "profile3.Dimensions.Constraint"
3622: profile3.Dimensions.Constraint = False
3623: stepName = "profile3.Dimensions.AddLength"
3624: dimension8 = profile3.Dimensions.AddLength(line4)
3625: stepName = "profile3.Dimensions.AddLength"
3626: dimension9 = profile3.Dimensions.AddLength(line5)
3627: stepName = "profile3.End"
3628: validation10 = profile3.[End](12)
3629: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3630: stepName = "profile3.Visible"
3631: profile3.Visible = False
3632: stepName = "helpers.BodyVolume"
3633: volume11 = BodyVolume(doc)
3634: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3635: array38 = TypedArray("Profile", New Object() {profile3})
3636: model = doc.Models.AddFiniteExtrudedProtrusion(1, array38, PlaneSide(plane1, 2, 2), 0.01)
3637: stepName = "helpers.CheckFeature"
3638: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3639: stepName = "model.ExtrudedProtrusions.Item"
3640: feature12 = model.ExtrudedProtrusions.Item(1)
3641: stepName = "helpers.FaceAt"
3642: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
3643: stepName = "helpers.BodyVolume"
3644: volume15 = BodyVolume(doc)
3645: stepName = "model.Thinwalls.Add"
3646: array39 = TypedArray("Face", New Object() {face14})
3647: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.002, array39)
3648: stepName = "helpers.CheckFeature"
3649: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P07a"
3651: stepName = "helpers.BasePlane"
3652: plane1 = BasePlane(doc, "XY")
3653: stepName = "doc.ProfileSets.Add"
3654: ps2 = doc.ProfileSets.Add()
3655: stepName = "ps2.Profiles.Add"
3656: profile3 = ps2.Profiles.Add(plane1)
3657: stepName = "profile3.Lines2d.AddBy2Points"
3658: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
3659: stepName = "profile3.Lines2d.AddBy2Points"
3660: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
3661: stepName = "profile3.Lines2d.AddBy2Points"
3662: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
3663: stepName = "profile3.Lines2d.AddBy2Points"
3664: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3665: stepName = "profile3.Relations2d.AddKeypoint"
3666: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3667: stepName = "profile3.Relations2d.AddKeypoint"
3668: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3669: stepName = "profile3.Relations2d.AddKeypoint"
3670: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3671: stepName = "profile3.Relations2d.AddKeypoint"
3672: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3673: stepName = "profile3.Relations2d.AddFix"
3674: profile3.Relations2d.AddFix(line4)
3675: stepName = "profile3.Relations2d.AddFix"
3676: profile3.Relations2d.AddFix(line6)
3677: stepName = "profile3.Dimensions.Constraint"
3678: profile3.Dimensions.Constraint = False
3679: stepName = "profile3.Dimensions.AddLength"
3680: dimension8 = profile3.Dimensions.AddLength(line4)
3681: stepName = "profile3.Dimensions.AddLength"
3682: dimension9 = profile3.Dimensions.AddLength(line5)
3683: stepName = "profile3.End"
3684: validation10 = profile3.[End](12)
3685: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3686: stepName = "profile3.Visible"
3687: profile3.Visible = False
3688: stepName = "helpers.BodyVolume"
3689: volume11 = BodyVolume(doc)
3690: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3691: array40 = TypedArray("Profile", New Object() {profile3})
3692: model = doc.Models.AddFiniteExtrudedProtrusion(1, array40, PlaneSide(plane1, 2, 2), 0.005)
3693: stepName = "helpers.CheckFeature"
3694: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3695: stepName = "model.ExtrudedProtrusions.Item"
3696: feature12 = model.ExtrudedProtrusions.Item(1)
3697: stepName = "helpers.FaceAt"
3698: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
3699: stepName = "doc.RefPlanes.AddParallelByDistance"
3700: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3701: stepName = "doc.ProfileSets.Add"
3702: ps15 = doc.ProfileSets.Add()
3703: stepName = "ps15.Profiles.Add"
3704: profile16 = ps15.Profiles.Add(plane14)
3705: stepName = "profile16.Holes2d.Add"
3706: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
3707: stepName = "profile16.End"
3708: validation18 = profile16.[End](1)
3709: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
3710: stepName = "profile16.Visible"
3711: profile16.Visible = False
3712: stepName = "doc.HoleDataCollection.Add"
3713: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
3714: stepName = "helpers.BodyVolume"
3715: volume21 = BodyVolume(doc)
3716: stepName = "model.Holes.AddThroughAll"
3717: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
3718: stepName = "helpers.CheckFeature"
3719: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
3720: stepName = "helpers.BasePlane"
3721: plane22 = BasePlane(doc, "XY")
3722: stepName = "helpers.BodyVolume"
3723: volume24 = BodyVolume(doc)
3724: stepName = "model.Patterns.AddByRectangular"
3725: array41 = TypedArray("Hole", New Object() {hole20})
3726: pattern23 = model.Patterns.AddByRectangular(1, array41, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
3727: stepName = "helpers.CheckFeature"
3728: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P07b"
3730: stepName = "helpers.BasePlane"
3731: plane1 = BasePlane(doc, "XY")
3732: stepName = "doc.ProfileSets.Add"
3733: ps2 = doc.ProfileSets.Add()
3734: stepName = "ps2.Profiles.Add"
3735: profile3 = ps2.Profiles.Add(plane1)
3736: stepName = "profile3.Lines2d.AddBy2Points"
3737: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
3738: stepName = "profile3.Lines2d.AddBy2Points"
3739: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
3740: stepName = "profile3.Lines2d.AddBy2Points"
3741: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
3742: stepName = "profile3.Lines2d.AddBy2Points"
3743: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3744: stepName = "profile3.Relations2d.AddKeypoint"
3745: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3746: stepName = "profile3.Relations2d.AddKeypoint"
3747: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3748: stepName = "profile3.Relations2d.AddKeypoint"
3749: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3750: stepName = "profile3.Relations2d.AddKeypoint"
3751: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3752: stepName = "profile3.Relations2d.AddFix"
3753: profile3.Relations2d.AddFix(line4)
3754: stepName = "profile3.Relations2d.AddFix"
3755: profile3.Relations2d.AddFix(line6)
3756: stepName = "profile3.Dimensions.Constraint"
3757: profile3.Dimensions.Constraint = False
3758: stepName = "profile3.Dimensions.AddLength"
3759: dimension8 = profile3.Dimensions.AddLength(line4)
3760: stepName = "profile3.Dimensions.AddLength"
3761: dimension9 = profile3.Dimensions.AddLength(line5)
3762: stepName = "profile3.End"
3763: validation10 = profile3.[End](12)
3764: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3765: stepName = "profile3.Visible"
3766: profile3.Visible = False
3767: stepName = "helpers.BodyVolume"
3768: volume11 = BodyVolume(doc)
3769: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3770: array42 = TypedArray("Profile", New Object() {profile3})
3771: model = doc.Models.AddFiniteExtrudedProtrusion(1, array42, PlaneSide(plane1, 2, 2), 0.005)
3772: stepName = "helpers.CheckFeature"
3773: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3774: stepName = "model.ExtrudedProtrusions.Item"
3775: feature12 = model.ExtrudedProtrusions.Item(1)
3776: stepName = "helpers.FaceAt"
3777: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
3778: stepName = "doc.RefPlanes.AddParallelByDistance"
3779: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3780: stepName = "doc.ProfileSets.Add"
3781: ps15 = doc.ProfileSets.Add()
3782: stepName = "ps15.Profiles.Add"
3783: profile16 = ps15.Profiles.Add(plane14)
3784: stepName = "profile16.Holes2d.Add"
3785: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
3786: stepName = "profile16.End"
3787: validation18 = profile16.[End](1)
3788: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
3789: stepName = "profile16.Visible"
3790: profile16.Visible = False
3791: stepName = "doc.HoleDataCollection.Add"
3792: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
3793: stepName = "helpers.BodyVolume"
3794: volume21 = BodyVolume(doc)
3795: stepName = "model.Holes.AddThroughAll"
3796: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
3797: stepName = "helpers.CheckFeature"
3798: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
3799: stepName = "helpers.BasePlane"
3800: plane22 = BasePlane(doc, "XY")
3801: stepName = "helpers.BodyVolume"
3802: volume24 = BodyVolume(doc)
3803: stepName = "model.Patterns.AddByRectangular"
3804: array43 = TypedArray("Hole", New Object() {hole20})
3805: pattern23 = model.Patterns.AddByRectangular(1, array43, plane22, 4, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
3806: stepName = "helpers.CheckFeature"
3807: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P08a"
3809: stepName = "helpers.BasePlane"
3810: plane1 = BasePlane(doc, "XY")
3811: stepName = "doc.ProfileSets.Add"
3812: ps2 = doc.ProfileSets.Add()
3813: stepName = "ps2.Profiles.Add"
3814: profile3 = ps2.Profiles.Add(plane1)
3815: stepName = "profile3.Circles2d.AddByCenterRadius"
3816: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
3817: stepName = "profile3.Relations2d.AddFix"
3818: profile3.Relations2d.AddFix(circle4)
3819: stepName = "profile3.Dimensions.Constraint"
3820: profile3.Dimensions.Constraint = False
3821: stepName = "profile3.Dimensions.AddCircularDiameter"
3822: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
3823: stepName = "profile3.End"
3824: validation6 = profile3.[End](12)
3825: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
3826: stepName = "profile3.Visible"
3827: profile3.Visible = False
3828: stepName = "helpers.BodyVolume"
3829: volume7 = BodyVolume(doc)
3830: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3831: array44 = TypedArray("Profile", New Object() {profile3})
3832: model = doc.Models.AddFiniteExtrudedProtrusion(1, array44, PlaneSide(plane1, 2, 2), 0.005)
3833: stepName = "helpers.CheckFeature"
3834: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3835: stepName = "model.ExtrudedProtrusions.Item"
3836: feature8 = model.ExtrudedProtrusions.Item(1)
3837: stepName = "helpers.FaceAt"
3838: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
3839: stepName = "doc.RefPlanes.AddParallelByDistance"
3840: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3841: stepName = "doc.ProfileSets.Add"
3842: ps11 = doc.ProfileSets.Add()
3843: stepName = "ps11.Profiles.Add"
3844: profile12 = ps11.Profiles.Add(plane10)
3845: stepName = "profile12.Holes2d.Add"
3846: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
3847: stepName = "profile12.End"
3848: validation14 = profile12.[End](1)
3849: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
3850: stepName = "profile12.Visible"
3851: profile12.Visible = False
3852: stepName = "doc.HoleDataCollection.Add"
3853: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
3854: stepName = "helpers.BodyVolume"
3855: volume17 = BodyVolume(doc)
3856: stepName = "model.Holes.AddThroughAll"
3857: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
3858: stepName = "helpers.CheckFeature"
3859: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
3860: stepName = "helpers.BasePlane"
3861: plane18 = BasePlane(doc, "XY")
3862: stepName = "helpers.BodyVolume"
3863: volume20 = BodyVolume(doc)
3864: stepName = "model.Patterns.AddByCircular"
3865: array45 = TypedArray("Hole", New Object() {hole16})
3866: array46 = TypedArray("Double", New Object() {0, 0, 0})
3867: pattern19 = model.Patterns.AddByCircular(1, array45, plane18, 6, 1.0471975511965976, array46, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
3868: stepName = "helpers.CheckFeature"
3869: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P08b"
3871: stepName = "helpers.BasePlane"
3872: plane1 = BasePlane(doc, "XY")
3873: stepName = "doc.ProfileSets.Add"
3874: ps2 = doc.ProfileSets.Add()
3875: stepName = "ps2.Profiles.Add"
3876: profile3 = ps2.Profiles.Add(plane1)
3877: stepName = "profile3.Circles2d.AddByCenterRadius"
3878: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
3879: stepName = "profile3.Relations2d.AddFix"
3880: profile3.Relations2d.AddFix(circle4)
3881: stepName = "profile3.Dimensions.Constraint"
3882: profile3.Dimensions.Constraint = False
3883: stepName = "profile3.Dimensions.AddCircularDiameter"
3884: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
3885: stepName = "profile3.End"
3886: validation6 = profile3.[End](12)
3887: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
3888: stepName = "profile3.Visible"
3889: profile3.Visible = False
3890: stepName = "helpers.BodyVolume"
3891: volume7 = BodyVolume(doc)
3892: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3893: array47 = TypedArray("Profile", New Object() {profile3})
3894: model = doc.Models.AddFiniteExtrudedProtrusion(1, array47, PlaneSide(plane1, 2, 2), 0.005)
3895: stepName = "helpers.CheckFeature"
3896: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3897: stepName = "model.ExtrudedProtrusions.Item"
3898: feature8 = model.ExtrudedProtrusions.Item(1)
3899: stepName = "helpers.FaceAt"
3900: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
3901: stepName = "doc.RefPlanes.AddParallelByDistance"
3902: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3903: stepName = "doc.ProfileSets.Add"
3904: ps11 = doc.ProfileSets.Add()
3905: stepName = "ps11.Profiles.Add"
3906: profile12 = ps11.Profiles.Add(plane10)
3907: stepName = "profile12.Holes2d.Add"
3908: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
3909: stepName = "profile12.End"
3910: validation14 = profile12.[End](1)
3911: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
3912: stepName = "profile12.Visible"
3913: profile12.Visible = False
3914: stepName = "doc.HoleDataCollection.Add"
3915: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
3916: stepName = "helpers.BodyVolume"
3917: volume17 = BodyVolume(doc)
3918: stepName = "model.Holes.AddThroughAll"
3919: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
3920: stepName = "helpers.CheckFeature"
3921: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
3922: stepName = "helpers.BasePlane"
3923: plane18 = BasePlane(doc, "XY")
3924: stepName = "helpers.BodyVolume"
3925: volume20 = BodyVolume(doc)
3926: stepName = "model.Patterns.AddByCircular"
3927: array48 = TypedArray("Hole", New Object() {hole16})
3928: array49 = TypedArray("Double", New Object() {0, 0, 0})
3929: pattern19 = model.Patterns.AddByCircular(1, array48, plane18, 8, 0.7853981633974483, array49, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
3930: stepName = "helpers.CheckFeature"
3931: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P09a"
3933: stepName = "helpers.BasePlane"
3934: plane1 = BasePlane(doc, "XY")
3935: stepName = "doc.ProfileSets.Add"
3936: ps2 = doc.ProfileSets.Add()
3937: stepName = "ps2.Profiles.Add"
3938: profile3 = ps2.Profiles.Add(plane1)
3939: stepName = "profile3.Lines2d.AddBy2Points"
3940: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3941: stepName = "profile3.Lines2d.AddBy2Points"
3942: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3943: stepName = "profile3.Lines2d.AddBy2Points"
3944: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3945: stepName = "profile3.Lines2d.AddBy2Points"
3946: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3947: stepName = "profile3.Relations2d.AddKeypoint"
3948: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3949: stepName = "profile3.Relations2d.AddKeypoint"
3950: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3951: stepName = "profile3.Relations2d.AddKeypoint"
3952: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3953: stepName = "profile3.Relations2d.AddKeypoint"
3954: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3955: stepName = "profile3.Relations2d.AddFix"
3956: profile3.Relations2d.AddFix(line4)
3957: stepName = "profile3.Relations2d.AddFix"
3958: profile3.Relations2d.AddFix(line6)
3959: stepName = "profile3.Dimensions.Constraint"
3960: profile3.Dimensions.Constraint = False
3961: stepName = "profile3.Dimensions.AddLength"
3962: dimension8 = profile3.Dimensions.AddLength(line4)
3963: stepName = "profile3.Dimensions.AddLength"
3964: dimension9 = profile3.Dimensions.AddLength(line5)
3965: stepName = "profile3.End"
3966: validation10 = profile3.[End](12)
3967: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3968: stepName = "profile3.Visible"
3969: profile3.Visible = False
3970: stepName = "helpers.BodyVolume"
3971: volume11 = BodyVolume(doc)
3972: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3973: array50 = TypedArray("Profile", New Object() {profile3})
3974: model = doc.Models.AddFiniteExtrudedProtrusion(1, array50, PlaneSide(plane1, 2, 2), 0.01)
3975: stepName = "helpers.CheckFeature"
3976: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3977: stepName = "model.ExtrudedProtrusions.Item"
3978: feature12 = model.ExtrudedProtrusions.Item(1)
3979: stepName = "helpers.FaceAt"
3980: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
3981: stepName = "doc.RefPlanes.AddParallelByDistance"
3982: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
3983: stepName = "doc.ProfileSets.Add"
3984: ps15 = doc.ProfileSets.Add()
3985: stepName = "ps15.Profiles.Add"
3986: profile16 = ps15.Profiles.Add(plane14)
3987: stepName = "profile16.Lines2d.AddBy2Points"
3988: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
3989: stepName = "profile16.Lines2d.AddBy2Points"
3990: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
3991: stepName = "profile16.Lines2d.AddBy2Points"
3992: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
3993: stepName = "profile16.Lines2d.AddBy2Points"
3994: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
3995: stepName = "profile16.Relations2d.AddKeypoint"
3996: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
3997: stepName = "profile16.Relations2d.AddKeypoint"
3998: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
3999: stepName = "profile16.Relations2d.AddKeypoint"
4000: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
4001: stepName = "profile16.Relations2d.AddKeypoint"
4002: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
4003: stepName = "profile16.Relations2d.AddFix"
4004: profile16.Relations2d.AddFix(line17)
4005: stepName = "profile16.Relations2d.AddFix"
4006: profile16.Relations2d.AddFix(line19)
4007: stepName = "profile16.Dimensions.Constraint"
4008: profile16.Dimensions.Constraint = False
4009: stepName = "profile16.Dimensions.AddLength"
4010: dimension21 = profile16.Dimensions.AddLength(line17)
4011: stepName = "profile16.Dimensions.AddLength"
4012: dimension22 = profile16.Dimensions.AddLength(line18)
4013: stepName = "profile16.End"
4014: validation23 = profile16.[End](1)
4015: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
4016: stepName = "profile16.Visible"
4017: profile16.Visible = False
4018: stepName = "helpers.BodyVolume"
4019: volume25 = BodyVolume(doc)
4020: stepName = "model.ExtrudedProtrusions.AddFinite"
4021: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
4022: stepName = "helpers.CheckFeature"
4023: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
4024: stepName = "helpers.BasePlane"
4025: plane26 = BasePlane(doc, "XZ")
4026: stepName = "helpers.BodyVolume"
4027: volume28 = BodyVolume(doc)
4028: stepName = "model.MirrorCopies.Add"
4029: array51 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
4030: mirror27 = model.MirrorCopies.Add(plane26, 1, array51)
4031: stepName = "helpers.CheckFeature"
4032: CheckFeature(doc, mirror27, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P09b"
4034: stepName = "helpers.BasePlane"
4035: plane1 = BasePlane(doc, "XY")
4036: stepName = "doc.ProfileSets.Add"
4037: ps2 = doc.ProfileSets.Add()
4038: stepName = "ps2.Profiles.Add"
4039: profile3 = ps2.Profiles.Add(plane1)
4040: stepName = "profile3.Lines2d.AddBy2Points"
4041: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4042: stepName = "profile3.Lines2d.AddBy2Points"
4043: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4044: stepName = "profile3.Lines2d.AddBy2Points"
4045: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4046: stepName = "profile3.Lines2d.AddBy2Points"
4047: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4048: stepName = "profile3.Relations2d.AddKeypoint"
4049: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4050: stepName = "profile3.Relations2d.AddKeypoint"
4051: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4052: stepName = "profile3.Relations2d.AddKeypoint"
4053: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4054: stepName = "profile3.Relations2d.AddKeypoint"
4055: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4056: stepName = "profile3.Relations2d.AddFix"
4057: profile3.Relations2d.AddFix(line4)
4058: stepName = "profile3.Relations2d.AddFix"
4059: profile3.Relations2d.AddFix(line6)
4060: stepName = "profile3.Dimensions.Constraint"
4061: profile3.Dimensions.Constraint = False
4062: stepName = "profile3.Dimensions.AddLength"
4063: dimension8 = profile3.Dimensions.AddLength(line4)
4064: stepName = "profile3.Dimensions.AddLength"
4065: dimension9 = profile3.Dimensions.AddLength(line5)
4066: stepName = "profile3.End"
4067: validation10 = profile3.[End](12)
4068: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4069: stepName = "profile3.Visible"
4070: profile3.Visible = False
4071: stepName = "helpers.BodyVolume"
4072: volume11 = BodyVolume(doc)
4073: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4074: array52 = TypedArray("Profile", New Object() {profile3})
4075: model = doc.Models.AddFiniteExtrudedProtrusion(1, array52, PlaneSide(plane1, 2, 2), 0.01)
4076: stepName = "helpers.CheckFeature"
4077: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4078: stepName = "model.ExtrudedProtrusions.Item"
4079: feature12 = model.ExtrudedProtrusions.Item(1)
4080: stepName = "helpers.FaceAt"
4081: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
4082: stepName = "doc.RefPlanes.AddParallelByDistance"
4083: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
4084: stepName = "doc.ProfileSets.Add"
4085: ps15 = doc.ProfileSets.Add()
4086: stepName = "ps15.Profiles.Add"
4087: profile16 = ps15.Profiles.Add(plane14)
4088: stepName = "profile16.Lines2d.AddBy2Points"
4089: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1))
4090: stepName = "profile16.Lines2d.AddBy2Points"
4091: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1))
4092: stepName = "profile16.Lines2d.AddBy2Points"
4093: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1))
4094: stepName = "profile16.Lines2d.AddBy2Points"
4095: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1))
4096: stepName = "profile16.Relations2d.AddKeypoint"
4097: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
4098: stepName = "profile16.Relations2d.AddKeypoint"
4099: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
4100: stepName = "profile16.Relations2d.AddKeypoint"
4101: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
4102: stepName = "profile16.Relations2d.AddKeypoint"
4103: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
4104: stepName = "profile16.Relations2d.AddFix"
4105: profile16.Relations2d.AddFix(line17)
4106: stepName = "profile16.Relations2d.AddFix"
4107: profile16.Relations2d.AddFix(line19)
4108: stepName = "profile16.Dimensions.Constraint"
4109: profile16.Dimensions.Constraint = False
4110: stepName = "profile16.Dimensions.AddLength"
4111: dimension21 = profile16.Dimensions.AddLength(line17)
4112: stepName = "profile16.Dimensions.AddLength"
4113: dimension22 = profile16.Dimensions.AddLength(line18)
4114: stepName = "profile16.End"
4115: validation23 = profile16.[End](1)
4116: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
4117: stepName = "profile16.Visible"
4118: profile16.Visible = False
4119: stepName = "helpers.BodyVolume"
4120: volume25 = BodyVolume(doc)
4121: stepName = "model.ExtrudedProtrusions.AddFinite"
4122: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
4123: stepName = "helpers.CheckFeature"
4124: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
4125: stepName = "helpers.BasePlane"
4126: plane26 = BasePlane(doc, "XZ")
4127: stepName = "helpers.BodyVolume"
4128: volume28 = BodyVolume(doc)
4129: stepName = "model.MirrorCopies.Add"
4130: array53 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
4131: mirror27 = model.MirrorCopies.Add(plane26, 1, array53)
4132: stepName = "helpers.CheckFeature"
4133: CheckFeature(doc, mirror27, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P10a"
4135: stepName = "helpers.BasePlane"
4136: plane1 = BasePlane(doc, "XY")
4137: stepName = "doc.ProfileSets.Add"
4138: ps2 = doc.ProfileSets.Add()
4139: stepName = "ps2.Profiles.Add"
4140: profile3 = ps2.Profiles.Add(plane1)
4141: stepName = "profile3.Lines2d.AddBy2Points"
4142: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
4143: stepName = "profile3.Dimensions.Constraint"
4144: profile3.Dimensions.Constraint = False
4145: stepName = "profile3.Dimensions.AddLength"
4146: dimension5 = profile3.Dimensions.AddLength(line4)
4147: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
4148: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
4149: stepName = "profile3.Dimensions.Constraint"
4150: profile3.Dimensions.Constraint = False
4151: stepName = "profile3.Dimensions.AddCircularDiameter"
4152: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
4153: stepName = "profile3.Lines2d.AddBy2Points"
4154: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
4155: stepName = "profile3.Dimensions.Constraint"
4156: profile3.Dimensions.Constraint = False
4157: stepName = "profile3.Dimensions.AddLength"
4158: dimension9 = profile3.Dimensions.AddLength(line8)
4159: stepName = "profile3.Relations2d.AddKeypoint"
4160: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
4161: stepName = "profile3.Relations2d.AddKeypoint"
4162: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
4163: stepName = "profile3.Relations2d.AddFix"
4164: profile3.Relations2d.AddFix(line4)
4165: stepName = "profile3.End"
4166: validation10 = profile3.[End](12)
4167: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4168: stepName = "profile3.Visible"
4169: profile3.Visible = False
4170: stepName = "helpers.BasePlane"
4171: plane11 = BasePlane(doc, "YZ")
4172: stepName = "doc.ProfileSets.Add"
4173: ps12 = doc.ProfileSets.Add()
4174: stepName = "ps12.Profiles.Add"
4175: profile13 = ps12.Profiles.Add(plane11)
4176: stepName = "profile13.Circles2d.AddByCenterRadius"
4177: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.002)
4178: stepName = "profile13.Relations2d.AddFix"
4179: profile13.Relations2d.AddFix(circle14)
4180: stepName = "profile13.Dimensions.Constraint"
4181: profile13.Dimensions.Constraint = False
4182: stepName = "profile13.Dimensions.AddCircularDiameter"
4183: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
4184: stepName = "profile13.End"
4185: validation16 = profile13.[End](1)
4186: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
4187: stepName = "profile13.Visible"
4188: profile13.Visible = False
4189: stepName = "helpers.BodyVolume"
4190: volume17 = BodyVolume(doc)
4191: stepName = "doc.Models.AddSweptProtrusion"
4192: array54 = TypedArray("Profile", New Object() {profile3})
4193: array55 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
4194: array56 = TypedArray("Profile", New Object() {profile13})
4195: array57 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
4196: array58 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
4197: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array54, array55, 1, array56, array57, array58, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
4198: stepName = "helpers.CheckFeature"
4199: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
4200: stepName = "model.SweptProtrusions.Item"
4201: feature18 = model.SweptProtrusions.Item(1)
            Case "P10b"
4203: stepName = "helpers.BasePlane"
4204: plane1 = BasePlane(doc, "XY")
4205: stepName = "doc.ProfileSets.Add"
4206: ps2 = doc.ProfileSets.Add()
4207: stepName = "ps2.Profiles.Add"
4208: profile3 = ps2.Profiles.Add(plane1)
4209: stepName = "profile3.Lines2d.AddBy2Points"
4210: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
4211: stepName = "profile3.Dimensions.Constraint"
4212: profile3.Dimensions.Constraint = False
4213: stepName = "profile3.Dimensions.AddLength"
4214: dimension5 = profile3.Dimensions.AddLength(line4)
4215: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
4216: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
4217: stepName = "profile3.Dimensions.Constraint"
4218: profile3.Dimensions.Constraint = False
4219: stepName = "profile3.Dimensions.AddCircularDiameter"
4220: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
4221: stepName = "profile3.Lines2d.AddBy2Points"
4222: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
4223: stepName = "profile3.Dimensions.Constraint"
4224: profile3.Dimensions.Constraint = False
4225: stepName = "profile3.Dimensions.AddLength"
4226: dimension9 = profile3.Dimensions.AddLength(line8)
4227: stepName = "profile3.Relations2d.AddKeypoint"
4228: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
4229: stepName = "profile3.Relations2d.AddKeypoint"
4230: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
4231: stepName = "profile3.Relations2d.AddFix"
4232: profile3.Relations2d.AddFix(line4)
4233: stepName = "profile3.End"
4234: validation10 = profile3.[End](12)
4235: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4236: stepName = "profile3.Visible"
4237: profile3.Visible = False
4238: stepName = "helpers.BasePlane"
4239: plane11 = BasePlane(doc, "YZ")
4240: stepName = "doc.ProfileSets.Add"
4241: ps12 = doc.ProfileSets.Add()
4242: stepName = "ps12.Profiles.Add"
4243: profile13 = ps12.Profiles.Add(plane11)
4244: stepName = "profile13.Circles2d.AddByCenterRadius"
4245: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.0025)
4246: stepName = "profile13.Relations2d.AddFix"
4247: profile13.Relations2d.AddFix(circle14)
4248: stepName = "profile13.Dimensions.Constraint"
4249: profile13.Dimensions.Constraint = False
4250: stepName = "profile13.Dimensions.AddCircularDiameter"
4251: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
4252: stepName = "profile13.End"
4253: validation16 = profile13.[End](1)
4254: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
4255: stepName = "profile13.Visible"
4256: profile13.Visible = False
4257: stepName = "helpers.BodyVolume"
4258: volume17 = BodyVolume(doc)
4259: stepName = "doc.Models.AddSweptProtrusion"
4260: array59 = TypedArray("Profile", New Object() {profile3})
4261: array60 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
4262: array61 = TypedArray("Profile", New Object() {profile13})
4263: array62 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
4264: array63 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
4265: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array59, array60, 1, array61, array62, array63, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
4266: stepName = "helpers.CheckFeature"
4267: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
4268: stepName = "model.SweptProtrusions.Item"
4269: feature18 = model.SweptProtrusions.Item(1)
            Case "P11a"
4271: stepName = "helpers.BasePlane"
4272: plane1 = BasePlane(doc, "XY")
4273: stepName = "doc.ProfileSets.Add"
4274: ps2 = doc.ProfileSets.Add()
4275: stepName = "ps2.Profiles.Add"
4276: profile3 = ps2.Profiles.Add(plane1)
4277: stepName = "profile3.Lines2d.AddBy2Points"
4278: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
4279: stepName = "profile3.Lines2d.AddBy2Points"
4280: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
4281: stepName = "profile3.Lines2d.AddBy2Points"
4282: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
4283: stepName = "profile3.Lines2d.AddBy2Points"
4284: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
4285: stepName = "profile3.Relations2d.AddKeypoint"
4286: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4287: stepName = "profile3.Relations2d.AddKeypoint"
4288: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4289: stepName = "profile3.Relations2d.AddKeypoint"
4290: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4291: stepName = "profile3.Relations2d.AddKeypoint"
4292: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4293: stepName = "profile3.Relations2d.AddFix"
4294: profile3.Relations2d.AddFix(line4)
4295: stepName = "profile3.Relations2d.AddFix"
4296: profile3.Relations2d.AddFix(line6)
4297: stepName = "profile3.Dimensions.Constraint"
4298: profile3.Dimensions.Constraint = False
4299: stepName = "profile3.Dimensions.AddLength"
4300: dimension8 = profile3.Dimensions.AddLength(line4)
4301: stepName = "profile3.Dimensions.AddLength"
4302: dimension9 = profile3.Dimensions.AddLength(line5)
4303: stepName = "profile3.End"
4304: validation10 = profile3.[End](1)
4305: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4306: stepName = "profile3.Visible"
4307: profile3.Visible = False
4308: stepName = "helpers.BasePlane"
4309: plane11 = BasePlane(doc, "XY")
4310: stepName = "doc.RefPlanes.AddParallelByDistance"
4311: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 2, 2))
4312: stepName = "doc.ProfileSets.Add"
4313: ps13 = doc.ProfileSets.Add()
4314: stepName = "ps13.Profiles.Add"
4315: profile14 = ps13.Profiles.Add(plane12)
4316: stepName = "profile14.Circles2d.AddByCenterRadius"
4317: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.03, 0), Coordinate(profile14, 0.0, 0.0, 0.03, 1), 0.005)
4318: stepName = "profile14.Relations2d.AddFix"
4319: profile14.Relations2d.AddFix(circle15)
4320: stepName = "profile14.Dimensions.Constraint"
4321: profile14.Dimensions.Constraint = False
4322: stepName = "profile14.Dimensions.AddCircularDiameter"
4323: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
4324: stepName = "profile14.End"
4325: validation17 = profile14.[End](1)
4326: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
4327: stepName = "profile14.Visible"
4328: profile14.Visible = False
4329: stepName = "helpers.ValidateLoftSections"
4330: array64 = TypedArray("Profile", New Object() {profile3, profile14})
4331: array65 = TypedArray("Object", New Object() {plane1, plane12})
4332: ValidateLoftSections(array64, array65)
4333: stepName = "helpers.BodyVolume"
4334: volume18 = BodyVolume(doc)
4335: stepName = "doc.Models.AddLoftedProtrusion"
4336: array66 = TypedArray("Profile", New Object() {profile3, profile14})
4337: array67 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
4338: array68 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1)}), TypedArray("Double", New Object() {0, 0})})
4339: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array66, array67, array68, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
4340: stepName = "helpers.CheckFeature"
4341: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
4342: stepName = "model.LoftedProtrusions.Item"
4343: feature19 = model.LoftedProtrusions.Item(1)
            Case "P11b"
4345: stepName = "helpers.BasePlane"
4346: plane1 = BasePlane(doc, "XY")
4347: stepName = "doc.ProfileSets.Add"
4348: ps2 = doc.ProfileSets.Add()
4349: stepName = "ps2.Profiles.Add"
4350: profile3 = ps2.Profiles.Add(plane1)
4351: stepName = "profile3.Lines2d.AddBy2Points"
4352: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
4353: stepName = "profile3.Lines2d.AddBy2Points"
4354: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
4355: stepName = "profile3.Lines2d.AddBy2Points"
4356: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
4357: stepName = "profile3.Lines2d.AddBy2Points"
4358: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
4359: stepName = "profile3.Relations2d.AddKeypoint"
4360: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4361: stepName = "profile3.Relations2d.AddKeypoint"
4362: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4363: stepName = "profile3.Relations2d.AddKeypoint"
4364: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4365: stepName = "profile3.Relations2d.AddKeypoint"
4366: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4367: stepName = "profile3.Relations2d.AddFix"
4368: profile3.Relations2d.AddFix(line4)
4369: stepName = "profile3.Relations2d.AddFix"
4370: profile3.Relations2d.AddFix(line6)
4371: stepName = "profile3.Dimensions.Constraint"
4372: profile3.Dimensions.Constraint = False
4373: stepName = "profile3.Dimensions.AddLength"
4374: dimension8 = profile3.Dimensions.AddLength(line4)
4375: stepName = "profile3.Dimensions.AddLength"
4376: dimension9 = profile3.Dimensions.AddLength(line5)
4377: stepName = "profile3.End"
4378: validation10 = profile3.[End](1)
4379: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4380: stepName = "profile3.Visible"
4381: profile3.Visible = False
4382: stepName = "helpers.BasePlane"
4383: plane11 = BasePlane(doc, "XY")
4384: stepName = "doc.RefPlanes.AddParallelByDistance"
4385: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.04, PlaneSide(plane11, 2, 2))
4386: stepName = "doc.ProfileSets.Add"
4387: ps13 = doc.ProfileSets.Add()
4388: stepName = "ps13.Profiles.Add"
4389: profile14 = ps13.Profiles.Add(plane12)
4390: stepName = "profile14.Circles2d.AddByCenterRadius"
4391: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.04, 0), Coordinate(profile14, 0.0, 0.0, 0.04, 1), 0.005)
4392: stepName = "profile14.Relations2d.AddFix"
4393: profile14.Relations2d.AddFix(circle15)
4394: stepName = "profile14.Dimensions.Constraint"
4395: profile14.Dimensions.Constraint = False
4396: stepName = "profile14.Dimensions.AddCircularDiameter"
4397: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
4398: stepName = "profile14.End"
4399: validation17 = profile14.[End](1)
4400: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
4401: stepName = "profile14.Visible"
4402: profile14.Visible = False
4403: stepName = "helpers.ValidateLoftSections"
4404: array69 = TypedArray("Profile", New Object() {profile3, profile14})
4405: array70 = TypedArray("Object", New Object() {plane1, plane12})
4406: ValidateLoftSections(array69, array70)
4407: stepName = "helpers.BodyVolume"
4408: volume18 = BodyVolume(doc)
4409: stepName = "doc.Models.AddLoftedProtrusion"
4410: array71 = TypedArray("Profile", New Object() {profile3, profile14})
4411: array72 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
4412: array73 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1)}), TypedArray("Double", New Object() {0, 0})})
4413: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array71, array72, array73, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
4414: stepName = "helpers.CheckFeature"
4415: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
4416: stepName = "model.LoftedProtrusions.Item"
4417: feature19 = model.LoftedProtrusions.Item(1)
            Case "P12a"
4419: stepName = "helpers.ParametricPlate"
4420: model = ParametricPlate(doc, "plate_w", 20, 30, 10, "plate_w/2")
4421: stepName = "helpers.CheckFeature"
4422: CheckFeature(doc, model, 0.0, "add", "parametric plate", True)
            Case "P12b"
4424: stepName = "helpers.ParametricPlate"
4425: model = ParametricPlate(doc, "plate_w", 25, 30, 12.5, "plate_w/2")
4426: stepName = "helpers.CheckFeature"
4427: CheckFeature(doc, model, 0.0, "add", "parametric plate", True)
            Case "P13a"
4429: stepName = "helpers.BasePlane"
4430: plane1 = BasePlane(doc, "XY")
4431: stepName = "doc.RefPlanes.AddParallelByDistance"
4432: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.015, PlaneSide(plane1, 2, 2))
4433: stepName = "doc.ProfileSets.Add"
4434: ps3 = doc.ProfileSets.Add()
4435: stepName = "ps3.Profiles.Add"
4436: profile4 = ps3.Profiles.Add(plane2)
4437: stepName = "profile4.Circles2d.AddByCenterRadius"
4438: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.015, 0), Coordinate(profile4, 0.0, 0.0, 0.015, 1), 0.005)
4439: stepName = "profile4.Relations2d.AddFix"
4440: profile4.Relations2d.AddFix(circle5)
4441: stepName = "profile4.Dimensions.Constraint"
4442: profile4.Dimensions.Constraint = False
4443: stepName = "profile4.Dimensions.AddCircularDiameter"
4444: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
4445: stepName = "profile4.End"
4446: validation7 = profile4.[End](12)
4447: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
4448: stepName = "profile4.Visible"
4449: profile4.Visible = False
4450: stepName = "helpers.BodyVolume"
4451: volume8 = BodyVolume(doc)
4452: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4453: array74 = TypedArray("Profile", New Object() {profile4})
4454: model = doc.Models.AddFiniteExtrudedProtrusion(1, array74, PlaneSide(plane2, 2, 2), 0.005)
4455: stepName = "helpers.CheckFeature"
4456: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4457: stepName = "model.ExtrudedProtrusions.Item"
4458: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P13b"
4460: stepName = "helpers.BasePlane"
4461: plane1 = BasePlane(doc, "XY")
4462: stepName = "doc.RefPlanes.AddParallelByDistance"
4463: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.02, PlaneSide(plane1, 2, 2))
4464: stepName = "doc.ProfileSets.Add"
4465: ps3 = doc.ProfileSets.Add()
4466: stepName = "ps3.Profiles.Add"
4467: profile4 = ps3.Profiles.Add(plane2)
4468: stepName = "profile4.Circles2d.AddByCenterRadius"
4469: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.02, 0), Coordinate(profile4, 0.0, 0.0, 0.02, 1), 0.005)
4470: stepName = "profile4.Relations2d.AddFix"
4471: profile4.Relations2d.AddFix(circle5)
4472: stepName = "profile4.Dimensions.Constraint"
4473: profile4.Dimensions.Constraint = False
4474: stepName = "profile4.Dimensions.AddCircularDiameter"
4475: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
4476: stepName = "profile4.End"
4477: validation7 = profile4.[End](12)
4478: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
4479: stepName = "profile4.Visible"
4480: profile4.Visible = False
4481: stepName = "helpers.BodyVolume"
4482: volume8 = BodyVolume(doc)
4483: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4484: array75 = TypedArray("Profile", New Object() {profile4})
4485: model = doc.Models.AddFiniteExtrudedProtrusion(1, array75, PlaneSide(plane2, 2, 2), 0.005)
4486: stepName = "helpers.CheckFeature"
4487: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4488: stepName = "model.ExtrudedProtrusions.Item"
4489: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P14a"
4491: stepName = "helpers.Path3D"
4492: array76 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 0.02, 0.0, 0.0, 0.02, 0.02, 0.01})
4493: path1 = Path3D(doc, array76)
4494: stepName = "helpers.BasePlane"
4495: plane2 = BasePlane(doc, "YZ")
4496: stepName = "doc.ProfileSets.Add"
4497: ps3 = doc.ProfileSets.Add()
4498: stepName = "ps3.Profiles.Add"
4499: profile4 = ps3.Profiles.Add(plane2)
4500: stepName = "profile4.Circles2d.AddByCenterRadius"
4501: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.0, 0), Coordinate(profile4, 0.0, 0.0, 0.0, 1), 0.0015)
4502: stepName = "profile4.Relations2d.AddFix"
4503: profile4.Relations2d.AddFix(circle5)
4504: stepName = "profile4.Dimensions.Constraint"
4505: profile4.Dimensions.Constraint = False
4506: stepName = "profile4.Dimensions.AddCircularDiameter"
4507: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
4508: stepName = "profile4.End"
4509: validation7 = profile4.[End](1)
4510: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
4511: stepName = "profile4.Visible"
4512: profile4.Visible = False
4513: stepName = "helpers.BodyVolume"
4514: volume8 = BodyVolume(doc)
4515: stepName = "helpers.Sweep3D"
4516: model = Sweep3D(doc, path1, profile4)
4517: stepName = "helpers.CheckFeature"
4518: CheckFeature(doc, model, volume8, "add", "doc.Models.AddSweptProtrusion", True)
4519: stepName = "model.SweptProtrusions.Item"
4520: feature9 = model.SweptProtrusions.Item(1)
            Case "P14b"
4522: stepName = "helpers.Path3D"
4523: array77 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 0.02, 0.0, 0.0, 0.02, 0.02, 0.015})
4524: path1 = Path3D(doc, array77)
4525: stepName = "helpers.BasePlane"
4526: plane2 = BasePlane(doc, "YZ")
4527: stepName = "doc.ProfileSets.Add"
4528: ps3 = doc.ProfileSets.Add()
4529: stepName = "ps3.Profiles.Add"
4530: profile4 = ps3.Profiles.Add(plane2)
4531: stepName = "profile4.Circles2d.AddByCenterRadius"
4532: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.0, 0), Coordinate(profile4, 0.0, 0.0, 0.0, 1), 0.0015)
4533: stepName = "profile4.Relations2d.AddFix"
4534: profile4.Relations2d.AddFix(circle5)
4535: stepName = "profile4.Dimensions.Constraint"
4536: profile4.Dimensions.Constraint = False
4537: stepName = "profile4.Dimensions.AddCircularDiameter"
4538: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
4539: stepName = "profile4.End"
4540: validation7 = profile4.[End](1)
4541: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
4542: stepName = "profile4.Visible"
4543: profile4.Visible = False
4544: stepName = "helpers.BodyVolume"
4545: volume8 = BodyVolume(doc)
4546: stepName = "helpers.Sweep3D"
4547: model = Sweep3D(doc, path1, profile4)
4548: stepName = "helpers.CheckFeature"
4549: CheckFeature(doc, model, volume8, "add", "doc.Models.AddSweptProtrusion", True)
4550: stepName = "model.SweptProtrusions.Item"
4551: feature9 = model.SweptProtrusions.Item(1)
            Case "P15a"
4553: stepName = "helpers.BasePlane"
4554: plane1 = BasePlane(doc, "XY")
4555: stepName = "doc.ProfileSets.Add"
4556: ps2 = doc.ProfileSets.Add()
4557: stepName = "ps2.Profiles.Add"
4558: profile3 = ps2.Profiles.Add(plane1)
4559: stepName = "profile3.Lines2d.AddBy2Points"
4560: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4561: stepName = "profile3.Lines2d.AddBy2Points"
4562: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4563: stepName = "profile3.Lines2d.AddBy2Points"
4564: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4565: stepName = "profile3.Lines2d.AddBy2Points"
4566: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4567: stepName = "profile3.Relations2d.AddKeypoint"
4568: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4569: stepName = "profile3.Relations2d.AddKeypoint"
4570: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4571: stepName = "profile3.Relations2d.AddKeypoint"
4572: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4573: stepName = "profile3.Relations2d.AddKeypoint"
4574: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4575: stepName = "profile3.Relations2d.AddFix"
4576: profile3.Relations2d.AddFix(line4)
4577: stepName = "profile3.Relations2d.AddFix"
4578: profile3.Relations2d.AddFix(line6)
4579: stepName = "profile3.Dimensions.Constraint"
4580: profile3.Dimensions.Constraint = False
4581: stepName = "profile3.Dimensions.AddLength"
4582: dimension8 = profile3.Dimensions.AddLength(line4)
4583: stepName = "profile3.Dimensions.AddLength"
4584: dimension9 = profile3.Dimensions.AddLength(line5)
4585: stepName = "profile3.End"
4586: validation10 = profile3.[End](12)
4587: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4588: stepName = "profile3.Visible"
4589: profile3.Visible = False
4590: stepName = "helpers.BodyVolume"
4591: volume11 = BodyVolume(doc)
4592: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4593: array78 = TypedArray("Profile", New Object() {profile3})
4594: model = doc.Models.AddFiniteExtrudedProtrusion(1, array78, PlaneSide(plane1, 2, 2), 0.01)
4595: stepName = "helpers.CheckFeature"
4596: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4597: stepName = "model.ExtrudedProtrusions.Item"
4598: feature12 = model.ExtrudedProtrusions.Item(1)
4599: stepName = "helpers.ApplyAppearance"
4600: ApplyAppearance(doc, model, "red", "model")
            Case "P15b"
4602: stepName = "helpers.BasePlane"
4603: plane1 = BasePlane(doc, "XY")
4604: stepName = "doc.ProfileSets.Add"
4605: ps2 = doc.ProfileSets.Add()
4606: stepName = "ps2.Profiles.Add"
4607: profile3 = ps2.Profiles.Add(plane1)
4608: stepName = "profile3.Lines2d.AddBy2Points"
4609: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
4610: stepName = "profile3.Lines2d.AddBy2Points"
4611: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
4612: stepName = "profile3.Lines2d.AddBy2Points"
4613: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
4614: stepName = "profile3.Lines2d.AddBy2Points"
4615: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
4616: stepName = "profile3.Relations2d.AddKeypoint"
4617: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4618: stepName = "profile3.Relations2d.AddKeypoint"
4619: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4620: stepName = "profile3.Relations2d.AddKeypoint"
4621: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4622: stepName = "profile3.Relations2d.AddKeypoint"
4623: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4624: stepName = "profile3.Relations2d.AddFix"
4625: profile3.Relations2d.AddFix(line4)
4626: stepName = "profile3.Relations2d.AddFix"
4627: profile3.Relations2d.AddFix(line6)
4628: stepName = "profile3.Dimensions.Constraint"
4629: profile3.Dimensions.Constraint = False
4630: stepName = "profile3.Dimensions.AddLength"
4631: dimension8 = profile3.Dimensions.AddLength(line4)
4632: stepName = "profile3.Dimensions.AddLength"
4633: dimension9 = profile3.Dimensions.AddLength(line5)
4634: stepName = "profile3.End"
4635: validation10 = profile3.[End](12)
4636: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4637: stepName = "profile3.Visible"
4638: profile3.Visible = False
4639: stepName = "helpers.BodyVolume"
4640: volume11 = BodyVolume(doc)
4641: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4642: array79 = TypedArray("Profile", New Object() {profile3})
4643: model = doc.Models.AddFiniteExtrudedProtrusion(1, array79, PlaneSide(plane1, 2, 2), 0.01)
4644: stepName = "helpers.CheckFeature"
4645: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4646: stepName = "model.ExtrudedProtrusions.Item"
4647: feature12 = model.ExtrudedProtrusions.Item(1)
4648: stepName = "helpers.ApplyAppearance"
4649: ApplyAppearance(doc, model, "red", "model")
4650: stepName = "helpers.ApplyAppearance"
4651: ApplyAppearance(doc, model, "red", "model")
4652: stepName = "helpers.FaceAt"
4653: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
4654: stepName = "helpers.ApplyAppearance"
4655: ApplyAppearance(doc, face13, "blue", "face")
            Case "P16a"
4657: stepName = "helpers.BasePlane"
4658: plane1 = BasePlane(doc, "XY")
4659: stepName = "doc.ProfileSets.Add"
4660: ps2 = doc.ProfileSets.Add()
4661: stepName = "ps2.Profiles.Add"
4662: profile3 = ps2.Profiles.Add(plane1)
4663: stepName = "profile3.Circles2d.AddByCenterRadius"
4664: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
4665: stepName = "profile3.Relations2d.AddFix"
4666: profile3.Relations2d.AddFix(circle4)
4667: stepName = "profile3.Dimensions.Constraint"
4668: profile3.Dimensions.Constraint = False
4669: stepName = "profile3.Dimensions.AddCircularDiameter"
4670: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
4671: stepName = "profile3.End"
4672: validation6 = profile3.[End](12)
4673: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
4674: stepName = "profile3.Visible"
4675: profile3.Visible = False
4676: stepName = "helpers.BodyVolume"
4677: volume7 = BodyVolume(doc)
4678: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
4679: array80 = TypedArray("Profile", New Object() {profile3})
4680: model = doc.Models.AddFiniteExtrudedProtrusion(1, array80, PlaneSide(plane1, 2, 2), 0.02)
4681: stepName = "helpers.CheckFeature"
4682: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
4683: stepName = "model.ExtrudedProtrusions.Item"
4684: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "S01a"
4686: stepName = "helpers.BasePlane"
4687: plane1 = BasePlane(doc, "XY")
4688: stepName = "doc.ProfileSets.Add"
4689: ps2 = doc.ProfileSets.Add()
4690: stepName = "ps2.Profiles.Add"
4691: profile3 = ps2.Profiles.Add(plane1)
4692: stepName = "profile3.Lines2d.AddBy2Points"
4693: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4694: stepName = "profile3.Lines2d.AddBy2Points"
4695: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4696: stepName = "profile3.Lines2d.AddBy2Points"
4697: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4698: stepName = "profile3.Lines2d.AddBy2Points"
4699: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4700: stepName = "profile3.Relations2d.AddKeypoint"
4701: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4702: stepName = "profile3.Relations2d.AddKeypoint"
4703: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4704: stepName = "profile3.Relations2d.AddKeypoint"
4705: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4706: stepName = "profile3.Relations2d.AddKeypoint"
4707: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4708: stepName = "profile3.Relations2d.AddFix"
4709: profile3.Relations2d.AddFix(line4)
4710: stepName = "profile3.Relations2d.AddFix"
4711: profile3.Relations2d.AddFix(line6)
4712: stepName = "profile3.Dimensions.Constraint"
4713: profile3.Dimensions.Constraint = False
4714: stepName = "profile3.Dimensions.AddLength"
4715: dimension8 = profile3.Dimensions.AddLength(line4)
4716: stepName = "profile3.Dimensions.AddLength"
4717: dimension9 = profile3.Dimensions.AddLength(line5)
4718: stepName = "profile3.End"
4719: validation10 = profile3.[End](12)
4720: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4721: stepName = "profile3.Visible"
4722: profile3.Visible = False
4723: stepName = "doc.SetGlobalParameter"
4724: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4725: stepName = "doc.SetGlobalParameter"
4726: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4727: stepName = "doc.SetGlobalParameter"
4728: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4729: stepName = "helpers.BodyVolume"
4730: volume11 = BodyVolume(doc)
4731: stepName = "doc.Models.AddBaseTab"
4732: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4733: stepName = "helpers.CheckFeature"
4734: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
            Case "S01b"
4736: stepName = "helpers.BasePlane"
4737: plane1 = BasePlane(doc, "XY")
4738: stepName = "doc.ProfileSets.Add"
4739: ps2 = doc.ProfileSets.Add()
4740: stepName = "ps2.Profiles.Add"
4741: profile3 = ps2.Profiles.Add(plane1)
4742: stepName = "profile3.Lines2d.AddBy2Points"
4743: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4744: stepName = "profile3.Lines2d.AddBy2Points"
4745: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4746: stepName = "profile3.Lines2d.AddBy2Points"
4747: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4748: stepName = "profile3.Lines2d.AddBy2Points"
4749: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4750: stepName = "profile3.Relations2d.AddKeypoint"
4751: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4752: stepName = "profile3.Relations2d.AddKeypoint"
4753: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4754: stepName = "profile3.Relations2d.AddKeypoint"
4755: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4756: stepName = "profile3.Relations2d.AddKeypoint"
4757: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4758: stepName = "profile3.Relations2d.AddFix"
4759: profile3.Relations2d.AddFix(line4)
4760: stepName = "profile3.Relations2d.AddFix"
4761: profile3.Relations2d.AddFix(line6)
4762: stepName = "profile3.Dimensions.Constraint"
4763: profile3.Dimensions.Constraint = False
4764: stepName = "profile3.Dimensions.AddLength"
4765: dimension8 = profile3.Dimensions.AddLength(line4)
4766: stepName = "profile3.Dimensions.AddLength"
4767: dimension9 = profile3.Dimensions.AddLength(line5)
4768: stepName = "profile3.End"
4769: validation10 = profile3.[End](12)
4770: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4771: stepName = "profile3.Visible"
4772: profile3.Visible = False
4773: stepName = "doc.SetGlobalParameter"
4774: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.0025)
4775: stepName = "doc.SetGlobalParameter"
4776: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4777: stepName = "doc.SetGlobalParameter"
4778: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4779: stepName = "helpers.BodyVolume"
4780: volume11 = BodyVolume(doc)
4781: stepName = "doc.Models.AddBaseTab"
4782: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4783: stepName = "helpers.CheckFeature"
4784: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
            Case "S02a"
4786: stepName = "helpers.BasePlane"
4787: plane1 = BasePlane(doc, "XY")
4788: stepName = "doc.ProfileSets.Add"
4789: ps2 = doc.ProfileSets.Add()
4790: stepName = "ps2.Profiles.Add"
4791: profile3 = ps2.Profiles.Add(plane1)
4792: stepName = "profile3.Lines2d.AddBy2Points"
4793: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4794: stepName = "profile3.Lines2d.AddBy2Points"
4795: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4796: stepName = "profile3.Lines2d.AddBy2Points"
4797: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4798: stepName = "profile3.Lines2d.AddBy2Points"
4799: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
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
4823: stepName = "doc.SetGlobalParameter"
4824: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4825: stepName = "doc.SetGlobalParameter"
4826: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4827: stepName = "doc.SetGlobalParameter"
4828: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4829: stepName = "helpers.BodyVolume"
4830: volume11 = BodyVolume(doc)
4831: stepName = "doc.Models.AddBaseTab"
4832: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4833: stepName = "helpers.CheckFeature"
4834: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4835: stepName = "helpers.EdgeAt"
4836: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4837: stepName = "helpers.FlangeDiagnostic"
4838: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4839: stepName = "helpers.BodyVolume"
4840: volume15 = BodyVolume(doc)
4841: stepName = "model.MultiEdgeFlanges.Add"
4842: array81 = TypedArray("Object", New Object() {edge12})
4843: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array81, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4844: stepName = "helpers.CheckFeature"
4845: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02b"
4847: stepName = "helpers.BasePlane"
4848: plane1 = BasePlane(doc, "XY")
4849: stepName = "doc.ProfileSets.Add"
4850: ps2 = doc.ProfileSets.Add()
4851: stepName = "ps2.Profiles.Add"
4852: profile3 = ps2.Profiles.Add(plane1)
4853: stepName = "profile3.Lines2d.AddBy2Points"
4854: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4855: stepName = "profile3.Lines2d.AddBy2Points"
4856: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4857: stepName = "profile3.Lines2d.AddBy2Points"
4858: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4859: stepName = "profile3.Lines2d.AddBy2Points"
4860: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4861: stepName = "profile3.Relations2d.AddKeypoint"
4862: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4863: stepName = "profile3.Relations2d.AddKeypoint"
4864: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4865: stepName = "profile3.Relations2d.AddKeypoint"
4866: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4867: stepName = "profile3.Relations2d.AddKeypoint"
4868: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4869: stepName = "profile3.Relations2d.AddFix"
4870: profile3.Relations2d.AddFix(line4)
4871: stepName = "profile3.Relations2d.AddFix"
4872: profile3.Relations2d.AddFix(line6)
4873: stepName = "profile3.Dimensions.Constraint"
4874: profile3.Dimensions.Constraint = False
4875: stepName = "profile3.Dimensions.AddLength"
4876: dimension8 = profile3.Dimensions.AddLength(line4)
4877: stepName = "profile3.Dimensions.AddLength"
4878: dimension9 = profile3.Dimensions.AddLength(line5)
4879: stepName = "profile3.End"
4880: validation10 = profile3.[End](12)
4881: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4882: stepName = "profile3.Visible"
4883: profile3.Visible = False
4884: stepName = "doc.SetGlobalParameter"
4885: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4886: stepName = "doc.SetGlobalParameter"
4887: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4888: stepName = "doc.SetGlobalParameter"
4889: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4890: stepName = "helpers.BodyVolume"
4891: volume11 = BodyVolume(doc)
4892: stepName = "doc.Models.AddBaseTab"
4893: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4894: stepName = "helpers.CheckFeature"
4895: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4896: stepName = "helpers.EdgeAt"
4897: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4898: stepName = "helpers.FlangeDiagnostic"
4899: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.025, 0.001, 0.44, 1.5707963267948966)
4900: stepName = "helpers.BodyVolume"
4901: volume15 = BodyVolume(doc)
4902: stepName = "model.MultiEdgeFlanges.Add"
4903: array82 = TypedArray("Object", New Object() {edge12})
4904: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array82, 2, 0.025, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4905: stepName = "helpers.CheckFeature"
4906: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02c"
4908: stepName = "helpers.BasePlane"
4909: plane1 = BasePlane(doc, "XY")
4910: stepName = "doc.ProfileSets.Add"
4911: ps2 = doc.ProfileSets.Add()
4912: stepName = "ps2.Profiles.Add"
4913: profile3 = ps2.Profiles.Add(plane1)
4914: stepName = "profile3.Lines2d.AddBy2Points"
4915: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4916: stepName = "profile3.Lines2d.AddBy2Points"
4917: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4918: stepName = "profile3.Lines2d.AddBy2Points"
4919: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4920: stepName = "profile3.Lines2d.AddBy2Points"
4921: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4922: stepName = "profile3.Relations2d.AddKeypoint"
4923: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4924: stepName = "profile3.Relations2d.AddKeypoint"
4925: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4926: stepName = "profile3.Relations2d.AddKeypoint"
4927: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4928: stepName = "profile3.Relations2d.AddKeypoint"
4929: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4930: stepName = "profile3.Relations2d.AddFix"
4931: profile3.Relations2d.AddFix(line4)
4932: stepName = "profile3.Relations2d.AddFix"
4933: profile3.Relations2d.AddFix(line6)
4934: stepName = "profile3.Dimensions.Constraint"
4935: profile3.Dimensions.Constraint = False
4936: stepName = "profile3.Dimensions.AddLength"
4937: dimension8 = profile3.Dimensions.AddLength(line4)
4938: stepName = "profile3.Dimensions.AddLength"
4939: dimension9 = profile3.Dimensions.AddLength(line5)
4940: stepName = "profile3.End"
4941: validation10 = profile3.[End](12)
4942: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4943: stepName = "profile3.Visible"
4944: profile3.Visible = False
4945: stepName = "doc.SetGlobalParameter"
4946: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4947: stepName = "doc.SetGlobalParameter"
4948: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4949: stepName = "doc.SetGlobalParameter"
4950: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4951: stepName = "helpers.BodyVolume"
4952: volume11 = BodyVolume(doc)
4953: stepName = "doc.Models.AddBaseTab"
4954: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4955: stepName = "helpers.CheckFeature"
4956: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4957: stepName = "helpers.EdgeAt"
4958: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4959: stepName = "helpers.FlangeDiagnostic"
4960: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.0471975511965976)
4961: stepName = "helpers.BodyVolume"
4962: volume15 = BodyVolume(doc)
4963: stepName = "model.MultiEdgeFlanges.Add"
4964: array83 = TypedArray("Object", New Object() {edge12})
4965: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array83, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.0471975511965976, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4966: stepName = "helpers.CheckFeature"
4967: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02d"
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
5025: array84 = TypedArray("Object", New Object() {edge12})
5026: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array84, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igInsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5027: stepName = "helpers.CheckFeature"
5028: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02e"
5030: stepName = "helpers.BasePlane"
5031: plane1 = BasePlane(doc, "XY")
5032: stepName = "doc.ProfileSets.Add"
5033: ps2 = doc.ProfileSets.Add()
5034: stepName = "ps2.Profiles.Add"
5035: profile3 = ps2.Profiles.Add(plane1)
5036: stepName = "profile3.Lines2d.AddBy2Points"
5037: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5038: stepName = "profile3.Lines2d.AddBy2Points"
5039: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5040: stepName = "profile3.Lines2d.AddBy2Points"
5041: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5042: stepName = "profile3.Lines2d.AddBy2Points"
5043: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5044: stepName = "profile3.Relations2d.AddKeypoint"
5045: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5046: stepName = "profile3.Relations2d.AddKeypoint"
5047: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5048: stepName = "profile3.Relations2d.AddKeypoint"
5049: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5050: stepName = "profile3.Relations2d.AddKeypoint"
5051: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5052: stepName = "profile3.Relations2d.AddFix"
5053: profile3.Relations2d.AddFix(line4)
5054: stepName = "profile3.Relations2d.AddFix"
5055: profile3.Relations2d.AddFix(line6)
5056: stepName = "profile3.Dimensions.Constraint"
5057: profile3.Dimensions.Constraint = False
5058: stepName = "profile3.Dimensions.AddLength"
5059: dimension8 = profile3.Dimensions.AddLength(line4)
5060: stepName = "profile3.Dimensions.AddLength"
5061: dimension9 = profile3.Dimensions.AddLength(line5)
5062: stepName = "profile3.End"
5063: validation10 = profile3.[End](12)
5064: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5065: stepName = "profile3.Visible"
5066: profile3.Visible = False
5067: stepName = "doc.SetGlobalParameter"
5068: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5069: stepName = "doc.SetGlobalParameter"
5070: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5071: stepName = "doc.SetGlobalParameter"
5072: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5073: stepName = "helpers.BodyVolume"
5074: volume11 = BodyVolume(doc)
5075: stepName = "doc.Models.AddBaseTab"
5076: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5077: stepName = "helpers.CheckFeature"
5078: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5079: stepName = "helpers.EdgeAt"
5080: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5081: stepName = "helpers.FlangeDiagnostic"
5082: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5083: stepName = "helpers.BodyVolume"
5084: volume15 = BodyVolume(doc)
5085: stepName = "model.MultiEdgeFlanges.Add"
5086: array85 = TypedArray("Object", New Object() {edge12})
5087: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array85, 2, 0.02, ApiConstant("FeaturePropertyConstants", "igOutside"), System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5088: stepName = "helpers.CheckFeature"
5089: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02f"
5091: stepName = "helpers.BasePlane"
5092: plane1 = BasePlane(doc, "XY")
5093: stepName = "doc.ProfileSets.Add"
5094: ps2 = doc.ProfileSets.Add()
5095: stepName = "ps2.Profiles.Add"
5096: profile3 = ps2.Profiles.Add(plane1)
5097: stepName = "profile3.Lines2d.AddBy2Points"
5098: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5099: stepName = "profile3.Lines2d.AddBy2Points"
5100: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5101: stepName = "profile3.Lines2d.AddBy2Points"
5102: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5103: stepName = "profile3.Lines2d.AddBy2Points"
5104: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5105: stepName = "profile3.Relations2d.AddKeypoint"
5106: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5107: stepName = "profile3.Relations2d.AddKeypoint"
5108: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5109: stepName = "profile3.Relations2d.AddKeypoint"
5110: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5111: stepName = "profile3.Relations2d.AddKeypoint"
5112: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5113: stepName = "profile3.Relations2d.AddFix"
5114: profile3.Relations2d.AddFix(line4)
5115: stepName = "profile3.Relations2d.AddFix"
5116: profile3.Relations2d.AddFix(line6)
5117: stepName = "profile3.Dimensions.Constraint"
5118: profile3.Dimensions.Constraint = False
5119: stepName = "profile3.Dimensions.AddLength"
5120: dimension8 = profile3.Dimensions.AddLength(line4)
5121: stepName = "profile3.Dimensions.AddLength"
5122: dimension9 = profile3.Dimensions.AddLength(line5)
5123: stepName = "profile3.End"
5124: validation10 = profile3.[End](12)
5125: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5126: stepName = "profile3.Visible"
5127: profile3.Visible = False
5128: stepName = "doc.SetGlobalParameter"
5129: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5130: stepName = "doc.SetGlobalParameter"
5131: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5132: stepName = "doc.SetGlobalParameter"
5133: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5134: stepName = "helpers.BodyVolume"
5135: volume11 = BodyVolume(doc)
5136: stepName = "doc.Models.AddBaseTab"
5137: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5138: stepName = "helpers.CheckFeature"
5139: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5140: stepName = "helpers.EdgeAt"
5141: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5142: stepName = "helpers.FlangeExtent"
5143: extent13 = FlangeExtent(edge12, "width")
5144: stepName = "helpers.FlangeWidth1"
5145: width114 = FlangeWidth1(edge12, "width", 0.02, 0.05)
5146: stepName = "helpers.FlangeWidth2"
5147: width215 = FlangeWidth2(edge12, "width", 0.02, 0.05)
5148: stepName = "helpers.FlangeDiagnostic"
5149: diagnostic16 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5150: stepName = "helpers.BodyVolume"
5151: volume18 = BodyVolume(doc)
5152: stepName = "model.MultiEdgeFlanges.Add"
5153: array86 = TypedArray("Object", New Object() {edge12})
5154: flange17 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array86, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, extent13, width114, width215, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5155: stepName = "helpers.CheckFeature"
5156: CheckFeature(doc, flange17, volume18, "add", "model.MultiEdgeFlanges.Add", False)
5157: stepName = "helpers.PartialFlange"
5158: PartialFlange(doc, model, 0.02, 0.05, -1.0)
            Case "S02g"
5160: stepName = "helpers.BasePlane"
5161: plane1 = BasePlane(doc, "XY")
5162: stepName = "doc.ProfileSets.Add"
5163: ps2 = doc.ProfileSets.Add()
5164: stepName = "ps2.Profiles.Add"
5165: profile3 = ps2.Profiles.Add(plane1)
5166: stepName = "profile3.Lines2d.AddBy2Points"
5167: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5168: stepName = "profile3.Lines2d.AddBy2Points"
5169: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5170: stepName = "profile3.Lines2d.AddBy2Points"
5171: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5172: stepName = "profile3.Lines2d.AddBy2Points"
5173: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5174: stepName = "profile3.Relations2d.AddKeypoint"
5175: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5176: stepName = "profile3.Relations2d.AddKeypoint"
5177: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5178: stepName = "profile3.Relations2d.AddKeypoint"
5179: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5180: stepName = "profile3.Relations2d.AddKeypoint"
5181: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5182: stepName = "profile3.Relations2d.AddFix"
5183: profile3.Relations2d.AddFix(line4)
5184: stepName = "profile3.Relations2d.AddFix"
5185: profile3.Relations2d.AddFix(line6)
5186: stepName = "profile3.Dimensions.Constraint"
5187: profile3.Dimensions.Constraint = False
5188: stepName = "profile3.Dimensions.AddLength"
5189: dimension8 = profile3.Dimensions.AddLength(line4)
5190: stepName = "profile3.Dimensions.AddLength"
5191: dimension9 = profile3.Dimensions.AddLength(line5)
5192: stepName = "profile3.End"
5193: validation10 = profile3.[End](12)
5194: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5195: stepName = "profile3.Visible"
5196: profile3.Visible = False
5197: stepName = "doc.SetGlobalParameter"
5198: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5199: stepName = "doc.SetGlobalParameter"
5200: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5201: stepName = "doc.SetGlobalParameter"
5202: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5203: stepName = "helpers.BodyVolume"
5204: volume11 = BodyVolume(doc)
5205: stepName = "doc.Models.AddBaseTab"
5206: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5207: stepName = "helpers.CheckFeature"
5208: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5209: stepName = "helpers.EdgeAt"
5210: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5211: stepName = "helpers.FlangeExtent"
5212: extent13 = FlangeExtent(edge12, "offset")
5213: stepName = "helpers.FlangeWidth1"
5214: width114 = FlangeWidth1(edge12, "offset", 0.01, 0.03)
5215: stepName = "helpers.FlangeWidth2"
5216: width215 = FlangeWidth2(edge12, "offset", 0.01, 0.03)
5217: stepName = "helpers.FlangeDiagnostic"
5218: diagnostic16 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5219: stepName = "helpers.BodyVolume"
5220: volume18 = BodyVolume(doc)
5221: stepName = "model.MultiEdgeFlanges.Add"
5222: array87 = TypedArray("Object", New Object() {edge12})
5223: flange17 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array87, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, extent13, width114, width215, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5224: stepName = "helpers.CheckFeature"
5225: CheckFeature(doc, flange17, volume18, "add", "model.MultiEdgeFlanges.Add", False)
5226: stepName = "helpers.PartialFlange"
5227: PartialFlange(doc, model, 0.01, -1.0, 0.03)
            Case "S02h"
5229: stepName = "helpers.BasePlane"
5230: plane1 = BasePlane(doc, "XY")
5231: stepName = "doc.ProfileSets.Add"
5232: ps2 = doc.ProfileSets.Add()
5233: stepName = "ps2.Profiles.Add"
5234: profile3 = ps2.Profiles.Add(plane1)
5235: stepName = "profile3.Lines2d.AddBy2Points"
5236: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5237: stepName = "profile3.Lines2d.AddBy2Points"
5238: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5239: stepName = "profile3.Lines2d.AddBy2Points"
5240: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5241: stepName = "profile3.Lines2d.AddBy2Points"
5242: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5243: stepName = "profile3.Relations2d.AddKeypoint"
5244: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5245: stepName = "profile3.Relations2d.AddKeypoint"
5246: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5247: stepName = "profile3.Relations2d.AddKeypoint"
5248: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5249: stepName = "profile3.Relations2d.AddKeypoint"
5250: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5251: stepName = "profile3.Relations2d.AddFix"
5252: profile3.Relations2d.AddFix(line4)
5253: stepName = "profile3.Relations2d.AddFix"
5254: profile3.Relations2d.AddFix(line6)
5255: stepName = "profile3.Dimensions.Constraint"
5256: profile3.Dimensions.Constraint = False
5257: stepName = "profile3.Dimensions.AddLength"
5258: dimension8 = profile3.Dimensions.AddLength(line4)
5259: stepName = "profile3.Dimensions.AddLength"
5260: dimension9 = profile3.Dimensions.AddLength(line5)
5261: stepName = "profile3.End"
5262: validation10 = profile3.[End](12)
5263: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5264: stepName = "profile3.Visible"
5265: profile3.Visible = False
5266: stepName = "doc.SetGlobalParameter"
5267: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5268: stepName = "doc.SetGlobalParameter"
5269: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5270: stepName = "doc.SetGlobalParameter"
5271: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5272: stepName = "helpers.BodyVolume"
5273: volume11 = BodyVolume(doc)
5274: stepName = "doc.Models.AddBaseTab"
5275: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5276: stepName = "helpers.CheckFeature"
5277: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5278: stepName = "helpers.EdgeAt"
5279: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5280: stepName = "helpers.FlangeDiagnostic"
5281: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5282: stepName = "helpers.BodyVolume"
5283: volume15 = BodyVolume(doc)
5284: stepName = "model.MultiEdgeFlanges.Add"
5285: array88 = TypedArray("Object", New Object() {edge12})
5286: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array88, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5287: stepName = "helpers.CheckFeature"
5288: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5289: stepName = "helpers.FlangeRelief"
5290: FlangeRelief(flange14, "default", -1.0, 0.001)
            Case "S03a"
5292: stepName = "helpers.BasePlane"
5293: plane1 = BasePlane(doc, "XY")
5294: stepName = "doc.ProfileSets.Add"
5295: ps2 = doc.ProfileSets.Add()
5296: stepName = "ps2.Profiles.Add"
5297: profile3 = ps2.Profiles.Add(plane1)
5298: stepName = "profile3.Lines2d.AddBy2Points"
5299: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5300: stepName = "profile3.Lines2d.AddBy2Points"
5301: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5302: stepName = "profile3.Lines2d.AddBy2Points"
5303: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5304: stepName = "profile3.Lines2d.AddBy2Points"
5305: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5306: stepName = "profile3.Relations2d.AddKeypoint"
5307: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5308: stepName = "profile3.Relations2d.AddKeypoint"
5309: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5310: stepName = "profile3.Relations2d.AddKeypoint"
5311: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5312: stepName = "profile3.Relations2d.AddKeypoint"
5313: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5314: stepName = "profile3.Relations2d.AddFix"
5315: profile3.Relations2d.AddFix(line4)
5316: stepName = "profile3.Relations2d.AddFix"
5317: profile3.Relations2d.AddFix(line6)
5318: stepName = "profile3.Dimensions.Constraint"
5319: profile3.Dimensions.Constraint = False
5320: stepName = "profile3.Dimensions.AddLength"
5321: dimension8 = profile3.Dimensions.AddLength(line4)
5322: stepName = "profile3.Dimensions.AddLength"
5323: dimension9 = profile3.Dimensions.AddLength(line5)
5324: stepName = "profile3.End"
5325: validation10 = profile3.[End](12)
5326: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5327: stepName = "profile3.Visible"
5328: profile3.Visible = False
5329: stepName = "doc.SetGlobalParameter"
5330: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5331: stepName = "doc.SetGlobalParameter"
5332: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5333: stepName = "doc.SetGlobalParameter"
5334: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5335: stepName = "helpers.BodyVolume"
5336: volume11 = BodyVolume(doc)
5337: stepName = "doc.Models.AddBaseTab"
5338: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5339: stepName = "helpers.CheckFeature"
5340: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5341: stepName = "helpers.BodyVolume"
5342: volume12 = BodyVolume(doc)
5343: stepName = "helpers.MultiFlange"
5344: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
5345: stepName = "helpers.CheckFeature"
5346: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03b"
5348: stepName = "helpers.BasePlane"
5349: plane1 = BasePlane(doc, "XY")
5350: stepName = "doc.ProfileSets.Add"
5351: ps2 = doc.ProfileSets.Add()
5352: stepName = "ps2.Profiles.Add"
5353: profile3 = ps2.Profiles.Add(plane1)
5354: stepName = "profile3.Lines2d.AddBy2Points"
5355: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5356: stepName = "profile3.Lines2d.AddBy2Points"
5357: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5358: stepName = "profile3.Lines2d.AddBy2Points"
5359: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5360: stepName = "profile3.Lines2d.AddBy2Points"
5361: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5362: stepName = "profile3.Relations2d.AddKeypoint"
5363: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5364: stepName = "profile3.Relations2d.AddKeypoint"
5365: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5366: stepName = "profile3.Relations2d.AddKeypoint"
5367: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5368: stepName = "profile3.Relations2d.AddKeypoint"
5369: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5370: stepName = "profile3.Relations2d.AddFix"
5371: profile3.Relations2d.AddFix(line4)
5372: stepName = "profile3.Relations2d.AddFix"
5373: profile3.Relations2d.AddFix(line6)
5374: stepName = "profile3.Dimensions.Constraint"
5375: profile3.Dimensions.Constraint = False
5376: stepName = "profile3.Dimensions.AddLength"
5377: dimension8 = profile3.Dimensions.AddLength(line4)
5378: stepName = "profile3.Dimensions.AddLength"
5379: dimension9 = profile3.Dimensions.AddLength(line5)
5380: stepName = "profile3.End"
5381: validation10 = profile3.[End](12)
5382: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5383: stepName = "profile3.Visible"
5384: profile3.Visible = False
5385: stepName = "doc.SetGlobalParameter"
5386: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5387: stepName = "doc.SetGlobalParameter"
5388: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5389: stepName = "doc.SetGlobalParameter"
5390: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5391: stepName = "helpers.BodyVolume"
5392: volume11 = BodyVolume(doc)
5393: stepName = "doc.Models.AddBaseTab"
5394: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5395: stepName = "helpers.CheckFeature"
5396: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5397: stepName = "helpers.BodyVolume"
5398: volume12 = BodyVolume(doc)
5399: stepName = "helpers.MultiFlange"
5400: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""square"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
5401: stepName = "helpers.CheckFeature"
5402: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03c"
5404: stepName = "helpers.BasePlane"
5405: plane1 = BasePlane(doc, "XY")
5406: stepName = "doc.ProfileSets.Add"
5407: ps2 = doc.ProfileSets.Add()
5408: stepName = "ps2.Profiles.Add"
5409: profile3 = ps2.Profiles.Add(plane1)
5410: stepName = "profile3.Lines2d.AddBy2Points"
5411: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5412: stepName = "profile3.Lines2d.AddBy2Points"
5413: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5414: stepName = "profile3.Lines2d.AddBy2Points"
5415: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5416: stepName = "profile3.Lines2d.AddBy2Points"
5417: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5418: stepName = "profile3.Relations2d.AddKeypoint"
5419: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5420: stepName = "profile3.Relations2d.AddKeypoint"
5421: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5422: stepName = "profile3.Relations2d.AddKeypoint"
5423: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5424: stepName = "profile3.Relations2d.AddKeypoint"
5425: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5426: stepName = "profile3.Relations2d.AddFix"
5427: profile3.Relations2d.AddFix(line4)
5428: stepName = "profile3.Relations2d.AddFix"
5429: profile3.Relations2d.AddFix(line6)
5430: stepName = "profile3.Dimensions.Constraint"
5431: profile3.Dimensions.Constraint = False
5432: stepName = "profile3.Dimensions.AddLength"
5433: dimension8 = profile3.Dimensions.AddLength(line4)
5434: stepName = "profile3.Dimensions.AddLength"
5435: dimension9 = profile3.Dimensions.AddLength(line5)
5436: stepName = "profile3.End"
5437: validation10 = profile3.[End](12)
5438: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5439: stepName = "profile3.Visible"
5440: profile3.Visible = False
5441: stepName = "doc.SetGlobalParameter"
5442: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5443: stepName = "doc.SetGlobalParameter"
5444: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5445: stepName = "doc.SetGlobalParameter"
5446: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5447: stepName = "helpers.BodyVolume"
5448: volume11 = BodyVolume(doc)
5449: stepName = "doc.Models.AddBaseTab"
5450: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5451: stepName = "helpers.CheckFeature"
5452: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5453: stepName = "helpers.BodyVolume"
5454: volume12 = BodyVolume(doc)
5455: stepName = "helpers.MultiFlange"
5456: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""tear"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
5457: stepName = "helpers.CheckFeature"
5458: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03d"
5460: stepName = "helpers.BasePlane"
5461: plane1 = BasePlane(doc, "XY")
5462: stepName = "doc.ProfileSets.Add"
5463: ps2 = doc.ProfileSets.Add()
5464: stepName = "ps2.Profiles.Add"
5465: profile3 = ps2.Profiles.Add(plane1)
5466: stepName = "profile3.Lines2d.AddBy2Points"
5467: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5468: stepName = "profile3.Lines2d.AddBy2Points"
5469: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5470: stepName = "profile3.Lines2d.AddBy2Points"
5471: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5472: stepName = "profile3.Lines2d.AddBy2Points"
5473: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5474: stepName = "profile3.Relations2d.AddKeypoint"
5475: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5476: stepName = "profile3.Relations2d.AddKeypoint"
5477: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5478: stepName = "profile3.Relations2d.AddKeypoint"
5479: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5480: stepName = "profile3.Relations2d.AddKeypoint"
5481: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5482: stepName = "profile3.Relations2d.AddFix"
5483: profile3.Relations2d.AddFix(line4)
5484: stepName = "profile3.Relations2d.AddFix"
5485: profile3.Relations2d.AddFix(line6)
5486: stepName = "profile3.Dimensions.Constraint"
5487: profile3.Dimensions.Constraint = False
5488: stepName = "profile3.Dimensions.AddLength"
5489: dimension8 = profile3.Dimensions.AddLength(line4)
5490: stepName = "profile3.Dimensions.AddLength"
5491: dimension9 = profile3.Dimensions.AddLength(line5)
5492: stepName = "profile3.End"
5493: validation10 = profile3.[End](12)
5494: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5495: stepName = "profile3.Visible"
5496: profile3.Visible = False
5497: stepName = "doc.SetGlobalParameter"
5498: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5499: stepName = "doc.SetGlobalParameter"
5500: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5501: stepName = "doc.SetGlobalParameter"
5502: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5503: stepName = "helpers.BodyVolume"
5504: volume11 = BodyVolume(doc)
5505: stepName = "doc.Models.AddBaseTab"
5506: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5507: stepName = "helpers.CheckFeature"
5508: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5509: stepName = "helpers.BodyVolume"
5510: volume12 = BodyVolume(doc)
5511: stepName = "helpers.MultiFlange"
5512: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":5,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
5513: stepName = "helpers.CheckFeature"
5514: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03e"
5516: stepName = "helpers.BasePlane"
5517: plane1 = BasePlane(doc, "XY")
5518: stepName = "doc.ProfileSets.Add"
5519: ps2 = doc.ProfileSets.Add()
5520: stepName = "ps2.Profiles.Add"
5521: profile3 = ps2.Profiles.Add(plane1)
5522: stepName = "profile3.Lines2d.AddBy2Points"
5523: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5524: stepName = "profile3.Lines2d.AddBy2Points"
5525: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5526: stepName = "profile3.Lines2d.AddBy2Points"
5527: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5528: stepName = "profile3.Lines2d.AddBy2Points"
5529: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5530: stepName = "profile3.Relations2d.AddKeypoint"
5531: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5532: stepName = "profile3.Relations2d.AddKeypoint"
5533: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5534: stepName = "profile3.Relations2d.AddKeypoint"
5535: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5536: stepName = "profile3.Relations2d.AddKeypoint"
5537: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5538: stepName = "profile3.Relations2d.AddFix"
5539: profile3.Relations2d.AddFix(line4)
5540: stepName = "profile3.Relations2d.AddFix"
5541: profile3.Relations2d.AddFix(line6)
5542: stepName = "profile3.Dimensions.Constraint"
5543: profile3.Dimensions.Constraint = False
5544: stepName = "profile3.Dimensions.AddLength"
5545: dimension8 = profile3.Dimensions.AddLength(line4)
5546: stepName = "profile3.Dimensions.AddLength"
5547: dimension9 = profile3.Dimensions.AddLength(line5)
5548: stepName = "profile3.End"
5549: validation10 = profile3.[End](12)
5550: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5551: stepName = "profile3.Visible"
5552: profile3.Visible = False
5553: stepName = "doc.SetGlobalParameter"
5554: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5555: stepName = "doc.SetGlobalParameter"
5556: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5557: stepName = "doc.SetGlobalParameter"
5558: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5559: stepName = "helpers.BodyVolume"
5560: volume11 = BodyVolume(doc)
5561: stepName = "doc.Models.AddBaseTab"
5562: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5563: stepName = "helpers.CheckFeature"
5564: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5565: stepName = "helpers.BodyVolume"
5566: volume12 = BodyVolume(doc)
5567: stepName = "helpers.MultiFlange"
5568: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.8}", 0.002, 0.001, 0.44)
5569: stepName = "helpers.CheckFeature"
5570: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S04a"
5572: stepName = "helpers.BasePlane"
5573: plane1 = BasePlane(doc, "XY")
5574: stepName = "doc.ProfileSets.Add"
5575: ps2 = doc.ProfileSets.Add()
5576: stepName = "ps2.Profiles.Add"
5577: profile3 = ps2.Profiles.Add(plane1)
5578: stepName = "profile3.Lines2d.AddBy2Points"
5579: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5580: stepName = "profile3.Lines2d.AddBy2Points"
5581: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5582: stepName = "profile3.Lines2d.AddBy2Points"
5583: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5584: stepName = "profile3.Lines2d.AddBy2Points"
5585: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5586: stepName = "profile3.Relations2d.AddKeypoint"
5587: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5588: stepName = "profile3.Relations2d.AddKeypoint"
5589: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5590: stepName = "profile3.Relations2d.AddKeypoint"
5591: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5592: stepName = "profile3.Relations2d.AddKeypoint"
5593: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5594: stepName = "profile3.Relations2d.AddFix"
5595: profile3.Relations2d.AddFix(line4)
5596: stepName = "profile3.Relations2d.AddFix"
5597: profile3.Relations2d.AddFix(line6)
5598: stepName = "profile3.Dimensions.Constraint"
5599: profile3.Dimensions.Constraint = False
5600: stepName = "profile3.Dimensions.AddLength"
5601: dimension8 = profile3.Dimensions.AddLength(line4)
5602: stepName = "profile3.Dimensions.AddLength"
5603: dimension9 = profile3.Dimensions.AddLength(line5)
5604: stepName = "profile3.End"
5605: validation10 = profile3.[End](12)
5606: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5607: stepName = "profile3.Visible"
5608: profile3.Visible = False
5609: stepName = "doc.SetGlobalParameter"
5610: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5611: stepName = "doc.SetGlobalParameter"
5612: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5613: stepName = "doc.SetGlobalParameter"
5614: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5615: stepName = "helpers.BodyVolume"
5616: volume11 = BodyVolume(doc)
5617: stepName = "doc.Models.AddBaseTab"
5618: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5619: stepName = "helpers.CheckFeature"
5620: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5621: stepName = "helpers.EdgeAt"
5622: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5623: stepName = "helpers.FlangeDiagnostic"
5624: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5625: stepName = "helpers.BodyVolume"
5626: volume15 = BodyVolume(doc)
5627: stepName = "model.MultiEdgeFlanges.Add"
5628: array89 = TypedArray("Object", New Object() {edge12})
5629: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array89, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5630: stepName = "helpers.CheckFeature"
5631: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5632: stepName = "helpers.BodyVolume"
5633: volume16 = BodyVolume(doc)
5634: stepName = "helpers.MakeHem"
5635: hem17 = MakeHem(doc, model, "single", "-Y", 0.001, 0.008, 0.002, 0.44)
5636: stepName = "helpers.CheckFeature"
5637: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04b"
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
5695: array90 = TypedArray("Object", New Object() {edge12})
5696: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array90, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5697: stepName = "helpers.CheckFeature"
5698: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5699: stepName = "helpers.BodyVolume"
5700: volume16 = BodyVolume(doc)
5701: stepName = "helpers.MakeHem"
5702: hem17 = MakeHem(doc, model, "single", "-Y", 0.0015, 0.008, 0.002, 0.44)
5703: stepName = "helpers.CheckFeature"
5704: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04c"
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
5758: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5759: stepName = "helpers.BodyVolume"
5760: volume15 = BodyVolume(doc)
5761: stepName = "model.MultiEdgeFlanges.Add"
5762: array91 = TypedArray("Object", New Object() {edge12})
5763: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array91, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5764: stepName = "helpers.CheckFeature"
5765: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5766: stepName = "helpers.BodyVolume"
5767: volume16 = BodyVolume(doc)
5768: stepName = "helpers.MakeHem"
5769: hem17 = MakeHem(doc, model, "double", "-Y", -1.0, -1.0, 0.002, 0.44)
5770: stepName = "helpers.CheckFeature"
5771: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04d"
5773: stepName = "helpers.BasePlane"
5774: plane1 = BasePlane(doc, "XY")
5775: stepName = "doc.ProfileSets.Add"
5776: ps2 = doc.ProfileSets.Add()
5777: stepName = "ps2.Profiles.Add"
5778: profile3 = ps2.Profiles.Add(plane1)
5779: stepName = "profile3.Lines2d.AddBy2Points"
5780: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5781: stepName = "profile3.Lines2d.AddBy2Points"
5782: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5783: stepName = "profile3.Lines2d.AddBy2Points"
5784: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5785: stepName = "profile3.Lines2d.AddBy2Points"
5786: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5787: stepName = "profile3.Relations2d.AddKeypoint"
5788: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5789: stepName = "profile3.Relations2d.AddKeypoint"
5790: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5791: stepName = "profile3.Relations2d.AddKeypoint"
5792: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5793: stepName = "profile3.Relations2d.AddKeypoint"
5794: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5795: stepName = "profile3.Relations2d.AddFix"
5796: profile3.Relations2d.AddFix(line4)
5797: stepName = "profile3.Relations2d.AddFix"
5798: profile3.Relations2d.AddFix(line6)
5799: stepName = "profile3.Dimensions.Constraint"
5800: profile3.Dimensions.Constraint = False
5801: stepName = "profile3.Dimensions.AddLength"
5802: dimension8 = profile3.Dimensions.AddLength(line4)
5803: stepName = "profile3.Dimensions.AddLength"
5804: dimension9 = profile3.Dimensions.AddLength(line5)
5805: stepName = "profile3.End"
5806: validation10 = profile3.[End](12)
5807: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5808: stepName = "profile3.Visible"
5809: profile3.Visible = False
5810: stepName = "doc.SetGlobalParameter"
5811: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5812: stepName = "doc.SetGlobalParameter"
5813: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5814: stepName = "doc.SetGlobalParameter"
5815: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5816: stepName = "helpers.BodyVolume"
5817: volume11 = BodyVolume(doc)
5818: stepName = "doc.Models.AddBaseTab"
5819: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5820: stepName = "helpers.CheckFeature"
5821: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5822: stepName = "helpers.EdgeAt"
5823: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5824: stepName = "helpers.FlangeDiagnostic"
5825: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5826: stepName = "helpers.BodyVolume"
5827: volume15 = BodyVolume(doc)
5828: stepName = "model.MultiEdgeFlanges.Add"
5829: array92 = TypedArray("Object", New Object() {edge12})
5830: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array92, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5831: stepName = "helpers.CheckFeature"
5832: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5833: stepName = "helpers.BodyVolume"
5834: volume16 = BodyVolume(doc)
5835: stepName = "helpers.MakeHem"
5836: hem17 = MakeHem(doc, model, "teardrop", "-Y", -1.0, -1.0, 0.002, 0.44)
5837: stepName = "helpers.CheckFeature"
5838: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04e"
5840: stepName = "helpers.BasePlane"
5841: plane1 = BasePlane(doc, "XY")
5842: stepName = "doc.ProfileSets.Add"
5843: ps2 = doc.ProfileSets.Add()
5844: stepName = "ps2.Profiles.Add"
5845: profile3 = ps2.Profiles.Add(plane1)
5846: stepName = "profile3.Lines2d.AddBy2Points"
5847: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5848: stepName = "profile3.Lines2d.AddBy2Points"
5849: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5850: stepName = "profile3.Lines2d.AddBy2Points"
5851: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5852: stepName = "profile3.Lines2d.AddBy2Points"
5853: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5854: stepName = "profile3.Relations2d.AddKeypoint"
5855: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5856: stepName = "profile3.Relations2d.AddKeypoint"
5857: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5858: stepName = "profile3.Relations2d.AddKeypoint"
5859: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5860: stepName = "profile3.Relations2d.AddKeypoint"
5861: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5862: stepName = "profile3.Relations2d.AddFix"
5863: profile3.Relations2d.AddFix(line4)
5864: stepName = "profile3.Relations2d.AddFix"
5865: profile3.Relations2d.AddFix(line6)
5866: stepName = "profile3.Dimensions.Constraint"
5867: profile3.Dimensions.Constraint = False
5868: stepName = "profile3.Dimensions.AddLength"
5869: dimension8 = profile3.Dimensions.AddLength(line4)
5870: stepName = "profile3.Dimensions.AddLength"
5871: dimension9 = profile3.Dimensions.AddLength(line5)
5872: stepName = "profile3.End"
5873: validation10 = profile3.[End](12)
5874: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5875: stepName = "profile3.Visible"
5876: profile3.Visible = False
5877: stepName = "doc.SetGlobalParameter"
5878: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5879: stepName = "doc.SetGlobalParameter"
5880: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5881: stepName = "doc.SetGlobalParameter"
5882: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5883: stepName = "helpers.BodyVolume"
5884: volume11 = BodyVolume(doc)
5885: stepName = "doc.Models.AddBaseTab"
5886: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5887: stepName = "helpers.CheckFeature"
5888: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5889: stepName = "helpers.EdgeAt"
5890: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5891: stepName = "helpers.FlangeDiagnostic"
5892: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5893: stepName = "helpers.BodyVolume"
5894: volume15 = BodyVolume(doc)
5895: stepName = "model.MultiEdgeFlanges.Add"
5896: array93 = TypedArray("Object", New Object() {edge12})
5897: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array93, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5898: stepName = "helpers.CheckFeature"
5899: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5900: stepName = "helpers.BodyVolume"
5901: volume16 = BodyVolume(doc)
5902: stepName = "helpers.MakeHem"
5903: hem17 = MakeHem(doc, model, "rolled", "-Y", -1.0, -1.0, 0.002, 0.44)
5904: stepName = "helpers.CheckFeature"
5905: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04f"
5907: stepName = "helpers.BasePlane"
5908: plane1 = BasePlane(doc, "XY")
5909: stepName = "doc.ProfileSets.Add"
5910: ps2 = doc.ProfileSets.Add()
5911: stepName = "ps2.Profiles.Add"
5912: profile3 = ps2.Profiles.Add(plane1)
5913: stepName = "profile3.Lines2d.AddBy2Points"
5914: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5915: stepName = "profile3.Lines2d.AddBy2Points"
5916: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5917: stepName = "profile3.Lines2d.AddBy2Points"
5918: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5919: stepName = "profile3.Lines2d.AddBy2Points"
5920: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5921: stepName = "profile3.Relations2d.AddKeypoint"
5922: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5923: stepName = "profile3.Relations2d.AddKeypoint"
5924: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5925: stepName = "profile3.Relations2d.AddKeypoint"
5926: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5927: stepName = "profile3.Relations2d.AddKeypoint"
5928: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5929: stepName = "profile3.Relations2d.AddFix"
5930: profile3.Relations2d.AddFix(line4)
5931: stepName = "profile3.Relations2d.AddFix"
5932: profile3.Relations2d.AddFix(line6)
5933: stepName = "profile3.Dimensions.Constraint"
5934: profile3.Dimensions.Constraint = False
5935: stepName = "profile3.Dimensions.AddLength"
5936: dimension8 = profile3.Dimensions.AddLength(line4)
5937: stepName = "profile3.Dimensions.AddLength"
5938: dimension9 = profile3.Dimensions.AddLength(line5)
5939: stepName = "profile3.End"
5940: validation10 = profile3.[End](12)
5941: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5942: stepName = "profile3.Visible"
5943: profile3.Visible = False
5944: stepName = "doc.SetGlobalParameter"
5945: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5946: stepName = "doc.SetGlobalParameter"
5947: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5948: stepName = "doc.SetGlobalParameter"
5949: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5950: stepName = "helpers.BodyVolume"
5951: volume11 = BodyVolume(doc)
5952: stepName = "doc.Models.AddBaseTab"
5953: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5954: stepName = "helpers.CheckFeature"
5955: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5956: stepName = "helpers.EdgeAt"
5957: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5958: stepName = "helpers.FlangeDiagnostic"
5959: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5960: stepName = "helpers.BodyVolume"
5961: volume15 = BodyVolume(doc)
5962: stepName = "model.MultiEdgeFlanges.Add"
5963: array94 = TypedArray("Object", New Object() {edge12})
5964: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array94, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5965: stepName = "helpers.CheckFeature"
5966: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5967: stepName = "helpers.BodyVolume"
5968: volume16 = BodyVolume(doc)
5969: stepName = "helpers.MakeHem"
5970: hem17 = MakeHem(doc, model, "single", "+Y", 0.001, 0.008, 0.002, 0.44)
5971: stepName = "helpers.CheckFeature"
5972: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04g"
5974: stepName = "helpers.BasePlane"
5975: plane1 = BasePlane(doc, "XY")
5976: stepName = "doc.ProfileSets.Add"
5977: ps2 = doc.ProfileSets.Add()
5978: stepName = "ps2.Profiles.Add"
5979: profile3 = ps2.Profiles.Add(plane1)
5980: stepName = "profile3.Lines2d.AddBy2Points"
5981: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5982: stepName = "profile3.Lines2d.AddBy2Points"
5983: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5984: stepName = "profile3.Lines2d.AddBy2Points"
5985: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5986: stepName = "profile3.Lines2d.AddBy2Points"
5987: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5988: stepName = "profile3.Relations2d.AddKeypoint"
5989: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5990: stepName = "profile3.Relations2d.AddKeypoint"
5991: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5992: stepName = "profile3.Relations2d.AddKeypoint"
5993: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5994: stepName = "profile3.Relations2d.AddKeypoint"
5995: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5996: stepName = "profile3.Relations2d.AddFix"
5997: profile3.Relations2d.AddFix(line4)
5998: stepName = "profile3.Relations2d.AddFix"
5999: profile3.Relations2d.AddFix(line6)
6000: stepName = "profile3.Dimensions.Constraint"
6001: profile3.Dimensions.Constraint = False
6002: stepName = "profile3.Dimensions.AddLength"
6003: dimension8 = profile3.Dimensions.AddLength(line4)
6004: stepName = "profile3.Dimensions.AddLength"
6005: dimension9 = profile3.Dimensions.AddLength(line5)
6006: stepName = "profile3.End"
6007: validation10 = profile3.[End](12)
6008: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6009: stepName = "profile3.Visible"
6010: profile3.Visible = False
6011: stepName = "doc.SetGlobalParameter"
6012: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6013: stepName = "doc.SetGlobalParameter"
6014: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6015: stepName = "doc.SetGlobalParameter"
6016: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6017: stepName = "helpers.BodyVolume"
6018: volume11 = BodyVolume(doc)
6019: stepName = "doc.Models.AddBaseTab"
6020: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6021: stepName = "helpers.CheckFeature"
6022: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6023: stepName = "helpers.EdgeAt"
6024: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6025: stepName = "helpers.FlangeDiagnostic"
6026: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6027: stepName = "helpers.BodyVolume"
6028: volume15 = BodyVolume(doc)
6029: stepName = "model.MultiEdgeFlanges.Add"
6030: array95 = TypedArray("Object", New Object() {edge12})
6031: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array95, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6032: stepName = "helpers.CheckFeature"
6033: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6034: stepName = "helpers.BodyVolume"
6035: volume16 = BodyVolume(doc)
6036: stepName = "helpers.MakeHem"
6037: hem17 = MakeHem(doc, model, "single", "-Y", 0.001, 0.012, 0.002, 0.44)
6038: stepName = "helpers.CheckFeature"
6039: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S05a"
6041: stepName = "helpers.BasePlane"
6042: plane1 = BasePlane(doc, "XY")
6043: stepName = "doc.ProfileSets.Add"
6044: ps2 = doc.ProfileSets.Add()
6045: stepName = "ps2.Profiles.Add"
6046: profile3 = ps2.Profiles.Add(plane1)
6047: stepName = "profile3.Lines2d.AddBy2Points"
6048: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6049: stepName = "profile3.Lines2d.AddBy2Points"
6050: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6051: stepName = "profile3.Lines2d.AddBy2Points"
6052: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6053: stepName = "profile3.Lines2d.AddBy2Points"
6054: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6055: stepName = "profile3.Relations2d.AddKeypoint"
6056: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6057: stepName = "profile3.Relations2d.AddKeypoint"
6058: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6059: stepName = "profile3.Relations2d.AddKeypoint"
6060: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6061: stepName = "profile3.Relations2d.AddKeypoint"
6062: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6063: stepName = "profile3.Relations2d.AddFix"
6064: profile3.Relations2d.AddFix(line4)
6065: stepName = "profile3.Relations2d.AddFix"
6066: profile3.Relations2d.AddFix(line6)
6067: stepName = "profile3.Dimensions.Constraint"
6068: profile3.Dimensions.Constraint = False
6069: stepName = "profile3.Dimensions.AddLength"
6070: dimension8 = profile3.Dimensions.AddLength(line4)
6071: stepName = "profile3.Dimensions.AddLength"
6072: dimension9 = profile3.Dimensions.AddLength(line5)
6073: stepName = "profile3.End"
6074: validation10 = profile3.[End](12)
6075: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6076: stepName = "profile3.Visible"
6077: profile3.Visible = False
6078: stepName = "doc.SetGlobalParameter"
6079: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6080: stepName = "doc.SetGlobalParameter"
6081: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6082: stepName = "doc.SetGlobalParameter"
6083: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6084: stepName = "helpers.BodyVolume"
6085: volume11 = BodyVolume(doc)
6086: stepName = "doc.Models.AddBaseTab"
6087: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6088: stepName = "helpers.CheckFeature"
6089: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6090: stepName = "helpers.BodyVolume"
6091: volume12 = BodyVolume(doc)
6092: stepName = "helpers.MultiFlange"
6093: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
6094: stepName = "helpers.CheckFeature"
6095: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
6096: stepName = "helpers.MakeFlatPattern"
6097: MakeFlatPattern(doc, model)
            Case "S06a"
6099: stepName = "helpers.BasePlane"
6100: plane1 = BasePlane(doc, "XY")
6101: stepName = "doc.ProfileSets.Add"
6102: ps2 = doc.ProfileSets.Add()
6103: stepName = "ps2.Profiles.Add"
6104: profile3 = ps2.Profiles.Add(plane1)
6105: stepName = "profile3.Lines2d.AddBy2Points"
6106: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6107: stepName = "profile3.Lines2d.AddBy2Points"
6108: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6109: stepName = "profile3.Lines2d.AddBy2Points"
6110: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6111: stepName = "profile3.Lines2d.AddBy2Points"
6112: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6113: stepName = "profile3.Relations2d.AddKeypoint"
6114: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6115: stepName = "profile3.Relations2d.AddKeypoint"
6116: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6117: stepName = "profile3.Relations2d.AddKeypoint"
6118: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6119: stepName = "profile3.Relations2d.AddKeypoint"
6120: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6121: stepName = "profile3.Relations2d.AddFix"
6122: profile3.Relations2d.AddFix(line4)
6123: stepName = "profile3.Relations2d.AddFix"
6124: profile3.Relations2d.AddFix(line6)
6125: stepName = "profile3.Dimensions.Constraint"
6126: profile3.Dimensions.Constraint = False
6127: stepName = "profile3.Dimensions.AddLength"
6128: dimension8 = profile3.Dimensions.AddLength(line4)
6129: stepName = "profile3.Dimensions.AddLength"
6130: dimension9 = profile3.Dimensions.AddLength(line5)
6131: stepName = "profile3.End"
6132: validation10 = profile3.[End](12)
6133: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6134: stepName = "profile3.Visible"
6135: profile3.Visible = False
6136: stepName = "doc.SetGlobalParameter"
6137: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6138: stepName = "doc.SetGlobalParameter"
6139: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6140: stepName = "doc.SetGlobalParameter"
6141: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6142: stepName = "helpers.BodyVolume"
6143: volume11 = BodyVolume(doc)
6144: stepName = "doc.Models.AddBaseTab"
6145: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6146: stepName = "helpers.CheckFeature"
6147: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6148: stepName = "helpers.EdgeAt"
6149: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6150: stepName = "helpers.FlangeDiagnostic"
6151: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6152: stepName = "helpers.BodyVolume"
6153: volume15 = BodyVolume(doc)
6154: stepName = "model.MultiEdgeFlanges.Add"
6155: array96 = TypedArray("Object", New Object() {edge12})
6156: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array96, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), ApiConstant("FlangeFeatureConstants", "seFlangeBendReliefRound"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6157: stepName = "helpers.CheckFeature"
6158: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6159: stepName = "helpers.FlangeRelief"
6160: FlangeRelief(flange14, "round", 0.003, -1.0)
            Case "S06b"
6162: stepName = "helpers.BasePlane"
6163: plane1 = BasePlane(doc, "XY")
6164: stepName = "doc.ProfileSets.Add"
6165: ps2 = doc.ProfileSets.Add()
6166: stepName = "ps2.Profiles.Add"
6167: profile3 = ps2.Profiles.Add(plane1)
6168: stepName = "profile3.Lines2d.AddBy2Points"
6169: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6170: stepName = "profile3.Lines2d.AddBy2Points"
6171: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6172: stepName = "profile3.Lines2d.AddBy2Points"
6173: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6174: stepName = "profile3.Lines2d.AddBy2Points"
6175: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6176: stepName = "profile3.Relations2d.AddKeypoint"
6177: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6178: stepName = "profile3.Relations2d.AddKeypoint"
6179: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6180: stepName = "profile3.Relations2d.AddKeypoint"
6181: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6182: stepName = "profile3.Relations2d.AddKeypoint"
6183: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6184: stepName = "profile3.Relations2d.AddFix"
6185: profile3.Relations2d.AddFix(line4)
6186: stepName = "profile3.Relations2d.AddFix"
6187: profile3.Relations2d.AddFix(line6)
6188: stepName = "profile3.Dimensions.Constraint"
6189: profile3.Dimensions.Constraint = False
6190: stepName = "profile3.Dimensions.AddLength"
6191: dimension8 = profile3.Dimensions.AddLength(line4)
6192: stepName = "profile3.Dimensions.AddLength"
6193: dimension9 = profile3.Dimensions.AddLength(line5)
6194: stepName = "profile3.End"
6195: validation10 = profile3.[End](12)
6196: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6197: stepName = "profile3.Visible"
6198: profile3.Visible = False
6199: stepName = "doc.SetGlobalParameter"
6200: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6201: stepName = "doc.SetGlobalParameter"
6202: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6203: stepName = "doc.SetGlobalParameter"
6204: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6205: stepName = "helpers.BodyVolume"
6206: volume11 = BodyVolume(doc)
6207: stepName = "doc.Models.AddBaseTab"
6208: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6209: stepName = "helpers.CheckFeature"
6210: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6211: stepName = "helpers.EdgeAt"
6212: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6213: stepName = "helpers.FlangeDiagnostic"
6214: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6215: stepName = "helpers.BodyVolume"
6216: volume15 = BodyVolume(doc)
6217: stepName = "model.MultiEdgeFlanges.Add"
6218: array97 = TypedArray("Object", New Object() {edge12})
6219: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array97, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6220: stepName = "helpers.CheckFeature"
6221: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6222: stepName = "helpers.FlangeRelief"
6223: FlangeRelief(flange14, "straight", 0.003, -1.0)
            Case "S06c"
6225: stepName = "helpers.BasePlane"
6226: plane1 = BasePlane(doc, "XY")
6227: stepName = "doc.ProfileSets.Add"
6228: ps2 = doc.ProfileSets.Add()
6229: stepName = "ps2.Profiles.Add"
6230: profile3 = ps2.Profiles.Add(plane1)
6231: stepName = "profile3.Lines2d.AddBy2Points"
6232: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6233: stepName = "profile3.Lines2d.AddBy2Points"
6234: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6235: stepName = "profile3.Lines2d.AddBy2Points"
6236: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6237: stepName = "profile3.Lines2d.AddBy2Points"
6238: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6239: stepName = "profile3.Relations2d.AddKeypoint"
6240: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6241: stepName = "profile3.Relations2d.AddKeypoint"
6242: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6243: stepName = "profile3.Relations2d.AddKeypoint"
6244: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6245: stepName = "profile3.Relations2d.AddKeypoint"
6246: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6247: stepName = "profile3.Relations2d.AddFix"
6248: profile3.Relations2d.AddFix(line4)
6249: stepName = "profile3.Relations2d.AddFix"
6250: profile3.Relations2d.AddFix(line6)
6251: stepName = "profile3.Dimensions.Constraint"
6252: profile3.Dimensions.Constraint = False
6253: stepName = "profile3.Dimensions.AddLength"
6254: dimension8 = profile3.Dimensions.AddLength(line4)
6255: stepName = "profile3.Dimensions.AddLength"
6256: dimension9 = profile3.Dimensions.AddLength(line5)
6257: stepName = "profile3.End"
6258: validation10 = profile3.[End](12)
6259: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6260: stepName = "profile3.Visible"
6261: profile3.Visible = False
6262: stepName = "doc.SetGlobalParameter"
6263: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6264: stepName = "doc.SetGlobalParameter"
6265: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6266: stepName = "doc.SetGlobalParameter"
6267: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6268: stepName = "helpers.BodyVolume"
6269: volume11 = BodyVolume(doc)
6270: stepName = "doc.Models.AddBaseTab"
6271: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6272: stepName = "helpers.CheckFeature"
6273: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6274: stepName = "helpers.EdgeAt"
6275: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6276: stepName = "helpers.FlangeDiagnostic"
6277: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6278: stepName = "helpers.BodyVolume"
6279: volume15 = BodyVolume(doc)
6280: stepName = "model.MultiEdgeFlanges.Add"
6281: array98 = TypedArray("Object", New Object() {edge12})
6282: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array98, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6283: stepName = "helpers.CheckFeature"
6284: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6285: stepName = "helpers.FlangeRelief"
6286: FlangeRelief(flange14, "default", 0.003, -1.0)
            Case "S06d"
6288: stepName = "helpers.BasePlane"
6289: plane1 = BasePlane(doc, "XY")
6290: stepName = "doc.ProfileSets.Add"
6291: ps2 = doc.ProfileSets.Add()
6292: stepName = "ps2.Profiles.Add"
6293: profile3 = ps2.Profiles.Add(plane1)
6294: stepName = "profile3.Lines2d.AddBy2Points"
6295: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6296: stepName = "profile3.Lines2d.AddBy2Points"
6297: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6298: stepName = "profile3.Lines2d.AddBy2Points"
6299: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6300: stepName = "profile3.Lines2d.AddBy2Points"
6301: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6302: stepName = "profile3.Relations2d.AddKeypoint"
6303: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6304: stepName = "profile3.Relations2d.AddKeypoint"
6305: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6306: stepName = "profile3.Relations2d.AddKeypoint"
6307: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6308: stepName = "profile3.Relations2d.AddKeypoint"
6309: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6310: stepName = "profile3.Relations2d.AddFix"
6311: profile3.Relations2d.AddFix(line4)
6312: stepName = "profile3.Relations2d.AddFix"
6313: profile3.Relations2d.AddFix(line6)
6314: stepName = "profile3.Dimensions.Constraint"
6315: profile3.Dimensions.Constraint = False
6316: stepName = "profile3.Dimensions.AddLength"
6317: dimension8 = profile3.Dimensions.AddLength(line4)
6318: stepName = "profile3.Dimensions.AddLength"
6319: dimension9 = profile3.Dimensions.AddLength(line5)
6320: stepName = "profile3.End"
6321: validation10 = profile3.[End](12)
6322: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6323: stepName = "profile3.Visible"
6324: profile3.Visible = False
6325: stepName = "doc.SetGlobalParameter"
6326: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6327: stepName = "doc.SetGlobalParameter"
6328: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6329: stepName = "doc.SetGlobalParameter"
6330: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6331: stepName = "helpers.BodyVolume"
6332: volume11 = BodyVolume(doc)
6333: stepName = "doc.Models.AddBaseTab"
6334: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6335: stepName = "helpers.CheckFeature"
6336: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6337: stepName = "helpers.EdgeAt"
6338: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
6339: stepName = "helpers.FlangeDiagnostic"
6340: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
6341: stepName = "helpers.BodyVolume"
6342: volume15 = BodyVolume(doc)
6343: stepName = "model.MultiEdgeFlanges.Add"
6344: array99 = TypedArray("Object", New Object() {edge12})
6345: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array99, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), ApiConstant("FlangeFeatureConstants", "seFlangeBendReliefRound"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
6346: stepName = "helpers.CheckFeature"
6347: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
6348: stepName = "helpers.FlangeRelief"
6349: FlangeRelief(flange14, "round", -1.0, -1.0)
            Case "S07a"
6351: stepName = "helpers.BasePlane"
6352: plane1 = BasePlane(doc, "XY")
6353: stepName = "doc.ProfileSets.Add"
6354: ps2 = doc.ProfileSets.Add()
6355: stepName = "ps2.Profiles.Add"
6356: profile3 = ps2.Profiles.Add(plane1)
6357: stepName = "profile3.Lines2d.AddBy2Points"
6358: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6359: stepName = "profile3.Lines2d.AddBy2Points"
6360: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6361: stepName = "profile3.Lines2d.AddBy2Points"
6362: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6363: stepName = "profile3.Lines2d.AddBy2Points"
6364: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6365: stepName = "profile3.Relations2d.AddKeypoint"
6366: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6367: stepName = "profile3.Relations2d.AddKeypoint"
6368: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6369: stepName = "profile3.Relations2d.AddKeypoint"
6370: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6371: stepName = "profile3.Relations2d.AddKeypoint"
6372: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6373: stepName = "profile3.Relations2d.AddFix"
6374: profile3.Relations2d.AddFix(line4)
6375: stepName = "profile3.Relations2d.AddFix"
6376: profile3.Relations2d.AddFix(line6)
6377: stepName = "profile3.Dimensions.Constraint"
6378: profile3.Dimensions.Constraint = False
6379: stepName = "profile3.Dimensions.AddLength"
6380: dimension8 = profile3.Dimensions.AddLength(line4)
6381: stepName = "profile3.Dimensions.AddLength"
6382: dimension9 = profile3.Dimensions.AddLength(line5)
6383: stepName = "profile3.End"
6384: validation10 = profile3.[End](12)
6385: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6386: stepName = "profile3.Visible"
6387: profile3.Visible = False
6388: stepName = "doc.SetGlobalParameter"
6389: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6390: stepName = "doc.SetGlobalParameter"
6391: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6392: stepName = "doc.SetGlobalParameter"
6393: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6394: stepName = "helpers.BodyVolume"
6395: volume11 = BodyVolume(doc)
6396: stepName = "doc.Models.AddBaseTab"
6397: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6398: stepName = "helpers.CheckFeature"
6399: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6400: stepName = "helpers.EdgeAt"
6401: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
6402: stepName = "helpers.BodyVolume"
6403: volume14 = BodyVolume(doc)
6404: stepName = "model.Rounds.Add"
6405: array100 = TypedArray("Edge", New Object() {edge12})
6406: array101 = TypedArray("Double", New Object() {0.003})
6407: round13 = model.Rounds.Add(1, array100, array101)
6408: stepName = "helpers.CheckFeature"
6409: CheckFeature(doc, round13, volume14, "change", "model.Rounds.Add", False)
            Case "S07b"
6411: stepName = "helpers.BasePlane"
6412: plane1 = BasePlane(doc, "XY")
6413: stepName = "doc.ProfileSets.Add"
6414: ps2 = doc.ProfileSets.Add()
6415: stepName = "ps2.Profiles.Add"
6416: profile3 = ps2.Profiles.Add(plane1)
6417: stepName = "profile3.Lines2d.AddBy2Points"
6418: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6419: stepName = "profile3.Lines2d.AddBy2Points"
6420: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6421: stepName = "profile3.Lines2d.AddBy2Points"
6422: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6423: stepName = "profile3.Lines2d.AddBy2Points"
6424: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6425: stepName = "profile3.Relations2d.AddKeypoint"
6426: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6427: stepName = "profile3.Relations2d.AddKeypoint"
6428: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6429: stepName = "profile3.Relations2d.AddKeypoint"
6430: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6431: stepName = "profile3.Relations2d.AddKeypoint"
6432: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6433: stepName = "profile3.Relations2d.AddFix"
6434: profile3.Relations2d.AddFix(line4)
6435: stepName = "profile3.Relations2d.AddFix"
6436: profile3.Relations2d.AddFix(line6)
6437: stepName = "profile3.Dimensions.Constraint"
6438: profile3.Dimensions.Constraint = False
6439: stepName = "profile3.Dimensions.AddLength"
6440: dimension8 = profile3.Dimensions.AddLength(line4)
6441: stepName = "profile3.Dimensions.AddLength"
6442: dimension9 = profile3.Dimensions.AddLength(line5)
6443: stepName = "profile3.End"
6444: validation10 = profile3.[End](12)
6445: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6446: stepName = "profile3.Visible"
6447: profile3.Visible = False
6448: stepName = "doc.SetGlobalParameter"
6449: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6450: stepName = "doc.SetGlobalParameter"
6451: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6452: stepName = "doc.SetGlobalParameter"
6453: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6454: stepName = "helpers.BodyVolume"
6455: volume11 = BodyVolume(doc)
6456: stepName = "doc.Models.AddBaseTab"
6457: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6458: stepName = "helpers.CheckFeature"
6459: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6460: stepName = "helpers.EdgeAt"
6461: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
6462: stepName = "helpers.BodyVolume"
6463: volume14 = BodyVolume(doc)
6464: stepName = "model.Rounds.Add"
6465: array102 = TypedArray("Edge", New Object() {edge12})
6466: array103 = TypedArray("Double", New Object() {0.005})
6467: round13 = model.Rounds.Add(1, array102, array103)
6468: stepName = "helpers.CheckFeature"
6469: CheckFeature(doc, round13, volume14, "change", "model.Rounds.Add", False)
            Case "S07c"
6471: stepName = "helpers.BasePlane"
6472: plane1 = BasePlane(doc, "XY")
6473: stepName = "doc.ProfileSets.Add"
6474: ps2 = doc.ProfileSets.Add()
6475: stepName = "ps2.Profiles.Add"
6476: profile3 = ps2.Profiles.Add(plane1)
6477: stepName = "profile3.Lines2d.AddBy2Points"
6478: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6479: stepName = "profile3.Lines2d.AddBy2Points"
6480: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6481: stepName = "profile3.Lines2d.AddBy2Points"
6482: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6483: stepName = "profile3.Lines2d.AddBy2Points"
6484: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6485: stepName = "profile3.Relations2d.AddKeypoint"
6486: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6487: stepName = "profile3.Relations2d.AddKeypoint"
6488: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6489: stepName = "profile3.Relations2d.AddKeypoint"
6490: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6491: stepName = "profile3.Relations2d.AddKeypoint"
6492: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6493: stepName = "profile3.Relations2d.AddFix"
6494: profile3.Relations2d.AddFix(line4)
6495: stepName = "profile3.Relations2d.AddFix"
6496: profile3.Relations2d.AddFix(line6)
6497: stepName = "profile3.Dimensions.Constraint"
6498: profile3.Dimensions.Constraint = False
6499: stepName = "profile3.Dimensions.AddLength"
6500: dimension8 = profile3.Dimensions.AddLength(line4)
6501: stepName = "profile3.Dimensions.AddLength"
6502: dimension9 = profile3.Dimensions.AddLength(line5)
6503: stepName = "profile3.End"
6504: validation10 = profile3.[End](12)
6505: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6506: stepName = "profile3.Visible"
6507: profile3.Visible = False
6508: stepName = "doc.SetGlobalParameter"
6509: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6510: stepName = "doc.SetGlobalParameter"
6511: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6512: stepName = "doc.SetGlobalParameter"
6513: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6514: stepName = "helpers.BodyVolume"
6515: volume11 = BodyVolume(doc)
6516: stepName = "doc.Models.AddBaseTab"
6517: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6518: stepName = "helpers.CheckFeature"
6519: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6520: stepName = "helpers.EdgeAt"
6521: edge12 = EdgeAt(model, 0.0, 0.0, 0.001, 2)
6522: stepName = "helpers.EdgeAt"
6523: edge13 = EdgeAt(model, 0.1, 0.0, 0.001, 2)
6524: stepName = "helpers.EdgeAt"
6525: edge14 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
6526: stepName = "helpers.EdgeAt"
6527: edge15 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
6528: stepName = "helpers.BodyVolume"
6529: volume17 = BodyVolume(doc)
6530: stepName = "model.Rounds.Add"
6531: array104 = TypedArray("Edge", New Object() {edge12, edge13, edge14, edge15})
6532: array105 = TypedArray("Double", New Object() {0.003, 0.003, 0.003, 0.003})
6533: round16 = model.Rounds.Add(4, array104, array105)
6534: stepName = "helpers.CheckFeature"
6535: CheckFeature(doc, round16, volume17, "change", "model.Rounds.Add", False)
            Case "S13a"
6537: stepName = "helpers.BasePlane"
6538: plane1 = BasePlane(doc, "XY")
6539: stepName = "doc.ProfileSets.Add"
6540: ps2 = doc.ProfileSets.Add()
6541: stepName = "ps2.Profiles.Add"
6542: profile3 = ps2.Profiles.Add(plane1)
6543: stepName = "profile3.Lines2d.AddBy2Points"
6544: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6545: stepName = "profile3.Lines2d.AddBy2Points"
6546: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6547: stepName = "profile3.Lines2d.AddBy2Points"
6548: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6549: stepName = "profile3.Lines2d.AddBy2Points"
6550: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6551: stepName = "profile3.Relations2d.AddKeypoint"
6552: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6553: stepName = "profile3.Relations2d.AddKeypoint"
6554: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6555: stepName = "profile3.Relations2d.AddKeypoint"
6556: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6557: stepName = "profile3.Relations2d.AddKeypoint"
6558: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6559: stepName = "profile3.Relations2d.AddFix"
6560: profile3.Relations2d.AddFix(line4)
6561: stepName = "profile3.Relations2d.AddFix"
6562: profile3.Relations2d.AddFix(line6)
6563: stepName = "profile3.Dimensions.Constraint"
6564: profile3.Dimensions.Constraint = False
6565: stepName = "profile3.Dimensions.AddLength"
6566: dimension8 = profile3.Dimensions.AddLength(line4)
6567: stepName = "profile3.Dimensions.AddLength"
6568: dimension9 = profile3.Dimensions.AddLength(line5)
6569: stepName = "profile3.End"
6570: validation10 = profile3.[End](12)
6571: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6572: stepName = "profile3.Visible"
6573: profile3.Visible = False
6574: stepName = "doc.SetGlobalParameter"
6575: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6576: stepName = "doc.SetGlobalParameter"
6577: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6578: stepName = "doc.SetGlobalParameter"
6579: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6580: stepName = "helpers.BodyVolume"
6581: volume11 = BodyVolume(doc)
6582: stepName = "doc.Models.AddBaseTab"
6583: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6584: stepName = "helpers.CheckFeature"
6585: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6586: stepName = "helpers.FaceAt"
6587: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
6588: stepName = "doc.RefPlanes.AddParallelByDistance"
6589: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
6590: stepName = "doc.ProfileSets.Add"
6591: ps14 = doc.ProfileSets.Add()
6592: stepName = "ps14.Profiles.Add"
6593: profile15 = ps14.Profiles.Add(plane13)
6594: stepName = "profile15.Holes2d.Add"
6595: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
6596: stepName = "profile15.End"
6597: validation17 = profile15.[End](1)
6598: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
6599: stepName = "profile15.Visible"
6600: profile15.Visible = False
6601: stepName = "doc.HoleDataCollection.Add"
6602: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
6603: stepName = "helpers.BodyVolume"
6604: volume20 = BodyVolume(doc)
6605: stepName = "model.Holes.AddThroughAll"
6606: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
6607: stepName = "helpers.CheckFeature"
6608: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
            Case "S13b"
6610: stepName = "helpers.BasePlane"
6611: plane1 = BasePlane(doc, "XY")
6612: stepName = "doc.ProfileSets.Add"
6613: ps2 = doc.ProfileSets.Add()
6614: stepName = "ps2.Profiles.Add"
6615: profile3 = ps2.Profiles.Add(plane1)
6616: stepName = "profile3.Lines2d.AddBy2Points"
6617: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6618: stepName = "profile3.Lines2d.AddBy2Points"
6619: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6620: stepName = "profile3.Lines2d.AddBy2Points"
6621: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6622: stepName = "profile3.Lines2d.AddBy2Points"
6623: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6624: stepName = "profile3.Relations2d.AddKeypoint"
6625: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6626: stepName = "profile3.Relations2d.AddKeypoint"
6627: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6628: stepName = "profile3.Relations2d.AddKeypoint"
6629: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6630: stepName = "profile3.Relations2d.AddKeypoint"
6631: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6632: stepName = "profile3.Relations2d.AddFix"
6633: profile3.Relations2d.AddFix(line4)
6634: stepName = "profile3.Relations2d.AddFix"
6635: profile3.Relations2d.AddFix(line6)
6636: stepName = "profile3.Dimensions.Constraint"
6637: profile3.Dimensions.Constraint = False
6638: stepName = "profile3.Dimensions.AddLength"
6639: dimension8 = profile3.Dimensions.AddLength(line4)
6640: stepName = "profile3.Dimensions.AddLength"
6641: dimension9 = profile3.Dimensions.AddLength(line5)
6642: stepName = "profile3.End"
6643: validation10 = profile3.[End](12)
6644: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6645: stepName = "profile3.Visible"
6646: profile3.Visible = False
6647: stepName = "doc.SetGlobalParameter"
6648: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6649: stepName = "doc.SetGlobalParameter"
6650: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6651: stepName = "doc.SetGlobalParameter"
6652: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6653: stepName = "helpers.BodyVolume"
6654: volume11 = BodyVolume(doc)
6655: stepName = "doc.Models.AddBaseTab"
6656: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6657: stepName = "helpers.CheckFeature"
6658: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6659: stepName = "helpers.FaceAt"
6660: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
6661: stepName = "doc.RefPlanes.AddParallelByDistance"
6662: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
6663: stepName = "doc.ProfileSets.Add"
6664: ps14 = doc.ProfileSets.Add()
6665: stepName = "ps14.Profiles.Add"
6666: profile15 = ps14.Profiles.Add(plane13)
6667: stepName = "profile15.Holes2d.Add"
6668: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
6669: stepName = "profile15.End"
6670: validation17 = profile15.[End](1)
6671: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
6672: stepName = "profile15.Visible"
6673: profile15.Visible = False
6674: stepName = "doc.HoleDataCollection.Add"
6675: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
6676: stepName = "helpers.BodyVolume"
6677: volume20 = BodyVolume(doc)
6678: stepName = "model.Holes.AddThroughAll"
6679: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
6680: stepName = "helpers.CheckFeature"
6681: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
6682: stepName = "helpers.BasePlane"
6683: plane21 = BasePlane(doc, "XY")
6684: stepName = "helpers.BodyVolume"
6685: volume23 = BodyVolume(doc)
6686: stepName = "model.Patterns.AddByRectangular"
6687: array106 = TypedArray("Hole", New Object() {hole19})
6688: pattern22 = model.Patterns.AddByRectangular(1, array106, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
6689: stepName = "helpers.CheckFeature"
6690: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
            Case "S13c"
6692: stepName = "helpers.BasePlane"
6693: plane1 = BasePlane(doc, "XY")
6694: stepName = "doc.ProfileSets.Add"
6695: ps2 = doc.ProfileSets.Add()
6696: stepName = "ps2.Profiles.Add"
6697: profile3 = ps2.Profiles.Add(plane1)
6698: stepName = "profile3.Lines2d.AddBy2Points"
6699: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6700: stepName = "profile3.Lines2d.AddBy2Points"
6701: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6702: stepName = "profile3.Lines2d.AddBy2Points"
6703: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6704: stepName = "profile3.Lines2d.AddBy2Points"
6705: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6706: stepName = "profile3.Relations2d.AddKeypoint"
6707: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6708: stepName = "profile3.Relations2d.AddKeypoint"
6709: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6710: stepName = "profile3.Relations2d.AddKeypoint"
6711: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6712: stepName = "profile3.Relations2d.AddKeypoint"
6713: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6714: stepName = "profile3.Relations2d.AddFix"
6715: profile3.Relations2d.AddFix(line4)
6716: stepName = "profile3.Relations2d.AddFix"
6717: profile3.Relations2d.AddFix(line6)
6718: stepName = "profile3.Dimensions.Constraint"
6719: profile3.Dimensions.Constraint = False
6720: stepName = "profile3.Dimensions.AddLength"
6721: dimension8 = profile3.Dimensions.AddLength(line4)
6722: stepName = "profile3.Dimensions.AddLength"
6723: dimension9 = profile3.Dimensions.AddLength(line5)
6724: stepName = "profile3.End"
6725: validation10 = profile3.[End](12)
6726: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6727: stepName = "profile3.Visible"
6728: profile3.Visible = False
6729: stepName = "doc.SetGlobalParameter"
6730: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6731: stepName = "doc.SetGlobalParameter"
6732: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6733: stepName = "doc.SetGlobalParameter"
6734: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6735: stepName = "helpers.BodyVolume"
6736: volume11 = BodyVolume(doc)
6737: stepName = "doc.Models.AddBaseTab"
6738: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6739: stepName = "helpers.CheckFeature"
6740: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6741: stepName = "helpers.FaceAt"
6742: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
6743: stepName = "doc.RefPlanes.AddParallelByDistance"
6744: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
6745: stepName = "doc.ProfileSets.Add"
6746: ps14 = doc.ProfileSets.Add()
6747: stepName = "ps14.Profiles.Add"
6748: profile15 = ps14.Profiles.Add(plane13)
6749: stepName = "profile15.Holes2d.Add"
6750: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
6751: stepName = "profile15.End"
6752: validation17 = profile15.[End](1)
6753: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
6754: stepName = "profile15.Visible"
6755: profile15.Visible = False
6756: stepName = "doc.HoleDataCollection.Add"
6757: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
6758: stepName = "helpers.BodyVolume"
6759: volume20 = BodyVolume(doc)
6760: stepName = "model.Holes.AddThroughAll"
6761: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
6762: stepName = "helpers.CheckFeature"
6763: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
6764: stepName = "helpers.BasePlane"
6765: plane21 = BasePlane(doc, "XY")
6766: stepName = "helpers.BodyVolume"
6767: volume23 = BodyVolume(doc)
6768: stepName = "model.Patterns.AddByRectangular"
6769: array107 = TypedArray("Hole", New Object() {hole19})
6770: pattern22 = model.Patterns.AddByRectangular(1, array107, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
6771: stepName = "helpers.CheckFeature"
6772: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
6773: stepName = "helpers.BasePlane"
6774: plane24 = BasePlane(doc, "YZ")
6775: stepName = "doc.RefPlanes.AddParallelByDistance"
6776: plane25 = doc.RefPlanes.AddParallelByDistance(plane24, 0.05, PlaneSide(plane24, 0, 2))
6777: stepName = "helpers.BasePlane"
6778: plane26 = BasePlane(doc, "YZ")
6779: stepName = "doc.RefPlanes.AddParallelByDistance"
6780: plane27 = doc.RefPlanes.AddParallelByDistance(plane26, 0.05, PlaneSide(plane26, 0, 2))
6781: stepName = "helpers.BodyVolume"
6782: volume29 = BodyVolume(doc)
6783: stepName = "model.MirrorCopies.Add"
6784: array108 = TypedArray("Object", New Object() {hole19, pattern22})
6785: mirror28 = model.MirrorCopies.Add(plane27, 2, array108)
6786: stepName = "helpers.CheckFeature"
6787: CheckFeature(doc, mirror28, volume29, "change", "model.MirrorCopies.Add", False)
            Case "S13d"
6789: stepName = "helpers.BasePlane"
6790: plane1 = BasePlane(doc, "XY")
6791: stepName = "doc.ProfileSets.Add"
6792: ps2 = doc.ProfileSets.Add()
6793: stepName = "ps2.Profiles.Add"
6794: profile3 = ps2.Profiles.Add(plane1)
6795: stepName = "profile3.Lines2d.AddBy2Points"
6796: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
6797: stepName = "profile3.Lines2d.AddBy2Points"
6798: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
6799: stepName = "profile3.Lines2d.AddBy2Points"
6800: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
6801: stepName = "profile3.Lines2d.AddBy2Points"
6802: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6803: stepName = "profile3.Relations2d.AddKeypoint"
6804: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6805: stepName = "profile3.Relations2d.AddKeypoint"
6806: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6807: stepName = "profile3.Relations2d.AddKeypoint"
6808: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6809: stepName = "profile3.Relations2d.AddKeypoint"
6810: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6811: stepName = "profile3.Relations2d.AddFix"
6812: profile3.Relations2d.AddFix(line4)
6813: stepName = "profile3.Relations2d.AddFix"
6814: profile3.Relations2d.AddFix(line6)
6815: stepName = "profile3.Dimensions.Constraint"
6816: profile3.Dimensions.Constraint = False
6817: stepName = "profile3.Dimensions.AddLength"
6818: dimension8 = profile3.Dimensions.AddLength(line4)
6819: stepName = "profile3.Dimensions.AddLength"
6820: dimension9 = profile3.Dimensions.AddLength(line5)
6821: stepName = "profile3.End"
6822: validation10 = profile3.[End](12)
6823: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
6824: stepName = "profile3.Visible"
6825: profile3.Visible = False
6826: stepName = "doc.SetGlobalParameter"
6827: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
6828: stepName = "doc.SetGlobalParameter"
6829: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
6830: stepName = "doc.SetGlobalParameter"
6831: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
6832: stepName = "helpers.BodyVolume"
6833: volume11 = BodyVolume(doc)
6834: stepName = "doc.Models.AddBaseTab"
6835: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
6836: stepName = "helpers.CheckFeature"
6837: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
6838: stepName = "helpers.FaceAt"
6839: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
6840: stepName = "doc.RefPlanes.AddParallelByDistance"
6841: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
6842: stepName = "doc.ProfileSets.Add"
6843: ps14 = doc.ProfileSets.Add()
6844: stepName = "ps14.Profiles.Add"
6845: profile15 = ps14.Profiles.Add(plane13)
6846: stepName = "profile15.Holes2d.Add"
6847: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
6848: stepName = "profile15.End"
6849: validation17 = profile15.[End](1)
6850: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
6851: stepName = "profile15.Visible"
6852: profile15.Visible = False
6853: stepName = "doc.HoleDataCollection.Add"
6854: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
6855: stepName = "helpers.BodyVolume"
6856: volume20 = BodyVolume(doc)
6857: stepName = "model.Holes.AddThroughAll"
6858: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
6859: stepName = "helpers.CheckFeature"
6860: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
6861: stepName = "helpers.BasePlane"
6862: plane21 = BasePlane(doc, "XY")
6863: stepName = "helpers.BodyVolume"
6864: volume23 = BodyVolume(doc)
6865: stepName = "model.Patterns.AddByRectangular"
6866: array109 = TypedArray("Hole", New Object() {hole19})
6867: pattern22 = model.Patterns.AddByRectangular(1, array109, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
6868: stepName = "helpers.CheckFeature"
6869: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
6870: stepName = "helpers.BasePlane"
6871: plane24 = BasePlane(doc, "YZ")
6872: stepName = "doc.RefPlanes.AddParallelByDistance"
6873: plane25 = doc.RefPlanes.AddParallelByDistance(plane24, 0.05, PlaneSide(plane24, 0, 2))
6874: stepName = "helpers.BasePlane"
6875: plane26 = BasePlane(doc, "YZ")
6876: stepName = "doc.RefPlanes.AddParallelByDistance"
6877: plane27 = doc.RefPlanes.AddParallelByDistance(plane26, 0.05, PlaneSide(plane26, 0, 2))
6878: stepName = "helpers.BodyVolume"
6879: volume29 = BodyVolume(doc)
6880: stepName = "model.MirrorCopies.Add"
6881: array110 = TypedArray("Object", New Object() {hole19, pattern22})
6882: mirror28 = model.MirrorCopies.Add(plane27, 2, array110)
6883: stepName = "helpers.CheckFeature"
6884: CheckFeature(doc, mirror28, volume29, "change", "model.MirrorCopies.Add", False)
6885: stepName = "helpers.MakeFlatPattern"
6886: MakeFlatPattern(doc, model)
            Case "A01a"
6888: stepName = "helpers.Dependency"
6889: filename1 = Dependency("P01a")
6890: stepName = "doc.Occurrences.AddByFilename"
6891: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6892: stepName = "helpers.ClearInitialRelations"
6893: ClearInitialRelations(occurrence2)
6894: stepName = "occurrence2.PutTransform"
6895: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6896: stepName = "doc.Relations3d.AddGround"
6897: ground3 = doc.Relations3d.AddGround(occurrence2)
6898: stepName = "helpers.Dependency"
6899: filename4 = Dependency("P02a")
6900: stepName = "doc.Occurrences.AddByFilename"
6901: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6902: stepName = "helpers.ClearInitialRelations"
6903: ClearInitialRelations(occurrence5)
6904: stepName = "occurrence5.PutTransform"
6905: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6906: stepName = "helpers.CheckAssembly"
6907: CheckAssembly(doc, 2, 1, 0)
            Case "A01b"
6909: stepName = "helpers.Dependency"
6910: filename1 = Dependency("P01a")
6911: stepName = "doc.Occurrences.AddByFilename"
6912: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6913: stepName = "helpers.ClearInitialRelations"
6914: ClearInitialRelations(occurrence2)
6915: stepName = "occurrence2.PutTransform"
6916: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6917: stepName = "doc.Relations3d.AddGround"
6918: ground3 = doc.Relations3d.AddGround(occurrence2)
6919: stepName = "helpers.Dependency"
6920: filename4 = Dependency("P02a")
6921: stepName = "doc.Occurrences.AddByFilename"
6922: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6923: stepName = "helpers.ClearInitialRelations"
6924: ClearInitialRelations(occurrence5)
6925: stepName = "occurrence5.PutTransform"
6926: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6927: stepName = "ground3.Delete"
6928: ground3.Delete()
6929: stepName = "helpers.CheckAssembly"
6930: CheckAssembly(doc, 2, 0, 0)
            Case "A01c"
6932: stepName = "helpers.Dependency"
6933: filename1 = Dependency("P01a")
6934: stepName = "doc.Occurrences.AddByFilename"
6935: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6936: stepName = "helpers.ClearInitialRelations"
6937: ClearInitialRelations(occurrence2)
6938: stepName = "occurrence2.PutTransform"
6939: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6940: stepName = "doc.Relations3d.AddGround"
6941: ground3 = doc.Relations3d.AddGround(occurrence2)
6942: stepName = "helpers.Dependency"
6943: filename4 = Dependency("P02a")
6944: stepName = "doc.Occurrences.AddByFilename"
6945: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6946: stepName = "helpers.ClearInitialRelations"
6947: ClearInitialRelations(occurrence5)
6948: stepName = "occurrence5.PutTransform"
6949: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6950: stepName = "doc.Relations3d.AddGround"
6951: ground6 = doc.Relations3d.AddGround(occurrence5)
6952: stepName = "helpers.CheckAssembly"
6953: CheckAssembly(doc, 2, 2, 0)
            Case "A01d"
6955: stepName = "helpers.Dependency"
6956: filename1 = Dependency("P01a")
6957: stepName = "doc.Occurrences.AddByFilename"
6958: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6959: stepName = "helpers.ClearInitialRelations"
6960: ClearInitialRelations(occurrence2)
6961: stepName = "occurrence2.PutTransform"
6962: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6963: stepName = "doc.Relations3d.AddGround"
6964: ground3 = doc.Relations3d.AddGround(occurrence2)
6965: stepName = "helpers.Dependency"
6966: filename4 = Dependency("P02a")
6967: stepName = "doc.Occurrences.AddByFilename"
6968: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6969: stepName = "helpers.ClearInitialRelations"
6970: ClearInitialRelations(occurrence5)
6971: stepName = "occurrence5.PutTransform"
6972: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6973: stepName = "occurrence5.Visible"
6974: occurrence5.Visible = False
6975: stepName = "helpers.CheckAssembly"
6976: CheckAssembly(doc, 2, 1, 0)
            Case "A01e"
6978: stepName = "helpers.Dependency"
6979: filename1 = Dependency("P01a")
6980: stepName = "doc.Occurrences.AddByFilename"
6981: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6982: stepName = "helpers.ClearInitialRelations"
6983: ClearInitialRelations(occurrence2)
6984: stepName = "occurrence2.PutTransform"
6985: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6986: stepName = "doc.Relations3d.AddGround"
6987: ground3 = doc.Relations3d.AddGround(occurrence2)
6988: stepName = "helpers.Dependency"
6989: filename4 = Dependency("P02a")
6990: stepName = "doc.Occurrences.AddByFilename"
6991: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6992: stepName = "helpers.ClearInitialRelations"
6993: ClearInitialRelations(occurrence5)
6994: stepName = "occurrence5.PutTransform"
6995: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6996: stepName = "helpers.SuppressOccurrence"
6997: SuppressOccurrence(occurrence5, True)
6998: stepName = "helpers.CheckAssembly"
6999: CheckAssembly(doc, 1, 1, 0)
            Case "A02a"
7001: stepName = "helpers.Dependency"
7002: filename1 = Dependency("P01a")
7003: stepName = "doc.Occurrences.AddByFilename"
7004: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7005: stepName = "helpers.ClearInitialRelations"
7006: ClearInitialRelations(occurrence2)
7007: stepName = "occurrence2.PutTransform"
7008: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7009: stepName = "doc.Relations3d.AddGround"
7010: ground3 = doc.Relations3d.AddGround(occurrence2)
7011: stepName = "helpers.Dependency"
7012: filename4 = Dependency("P02a")
7013: stepName = "doc.Occurrences.AddByFilename"
7014: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7015: stepName = "helpers.ClearInitialRelations"
7016: ClearInitialRelations(occurrence5)
7017: stepName = "occurrence5.PutTransform"
7018: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7019: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7020: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7021: stepName = "helpers.FaceAt"
7022: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
7023: stepName = "doc.CreateReference"
7024: reference8 = doc.CreateReference(occurrence5, face7)
7025: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7026: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7027: stepName = "helpers.FaceAt"
7028: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
7029: stepName = "doc.CreateReference"
7030: reference11 = doc.CreateReference(occurrence2, face10)
7031: stepName = "doc.Relations3d.AddPlanar"
7032: array111 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
7033: array112 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
7034: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array111, array112)
7035: stepName = "relation12.FixedOffset"
7036: relation12.FixedOffset = True
7037: stepName = "relation12.Offset"
7038: relation12.Offset = 0.0
7039: stepName = "relation12.NormalsAligned"
7040: relation12.NormalsAligned = False
7041: stepName = "helpers.CheckJoint"
7042: CheckJoint(relation12, "planar", 0.0, 0.0, False)
7043: stepName = "helpers.CheckAssembly"
7044: CheckAssembly(doc, 2, 2, 1)
            Case "A02b"
7046: stepName = "helpers.Dependency"
7047: filename1 = Dependency("P01a")
7048: stepName = "doc.Occurrences.AddByFilename"
7049: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7050: stepName = "helpers.ClearInitialRelations"
7051: ClearInitialRelations(occurrence2)
7052: stepName = "occurrence2.PutTransform"
7053: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7054: stepName = "doc.Relations3d.AddGround"
7055: ground3 = doc.Relations3d.AddGround(occurrence2)
7056: stepName = "helpers.Dependency"
7057: filename4 = Dependency("P02a")
7058: stepName = "doc.Occurrences.AddByFilename"
7059: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7060: stepName = "helpers.ClearInitialRelations"
7061: ClearInitialRelations(occurrence5)
7062: stepName = "occurrence5.PutTransform"
7063: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7064: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7065: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7066: stepName = "helpers.FaceAt"
7067: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
7068: stepName = "doc.CreateReference"
7069: reference8 = doc.CreateReference(occurrence5, face7)
7070: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7071: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7072: stepName = "helpers.FaceAt"
7073: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
7074: stepName = "doc.CreateReference"
7075: reference11 = doc.CreateReference(occurrence2, face10)
7076: stepName = "doc.Relations3d.AddPlanar"
7077: array113 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
7078: array114 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
7079: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array113, array114)
7080: stepName = "relation12.FixedOffset"
7081: relation12.FixedOffset = True
7082: stepName = "relation12.Offset"
7083: relation12.Offset = 0.005
7084: stepName = "relation12.NormalsAligned"
7085: relation12.NormalsAligned = False
7086: stepName = "helpers.CheckJoint"
7087: CheckJoint(relation12, "planar", 0.005, 0.0, False)
7088: stepName = "helpers.CheckAssembly"
7089: CheckAssembly(doc, 2, 2, 1)
            Case "A03a"
7091: stepName = "helpers.Dependency"
7092: filename1 = Dependency("P01a")
7093: stepName = "doc.Occurrences.AddByFilename"
7094: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7095: stepName = "helpers.ClearInitialRelations"
7096: ClearInitialRelations(occurrence2)
7097: stepName = "occurrence2.PutTransform"
7098: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7099: stepName = "doc.Relations3d.AddGround"
7100: ground3 = doc.Relations3d.AddGround(occurrence2)
7101: stepName = "helpers.Dependency"
7102: filename4 = Dependency("P02a")
7103: stepName = "doc.Occurrences.AddByFilename"
7104: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7105: stepName = "helpers.ClearInitialRelations"
7106: ClearInitialRelations(occurrence5)
7107: stepName = "occurrence5.PutTransform"
7108: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7109: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7110: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7111: stepName = "helpers.FaceAt"
7112: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
7113: stepName = "doc.CreateReference"
7114: reference8 = doc.CreateReference(occurrence5, face7)
7115: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7116: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7117: stepName = "helpers.FaceAt"
7118: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
7119: stepName = "doc.CreateReference"
7120: reference11 = doc.CreateReference(occurrence2, face10)
7121: stepName = "doc.Relations3d.AddPlanar"
7122: array115 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
7123: array116 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
7124: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array115, array116)
7125: stepName = "relation12.FixedOffset"
7126: relation12.FixedOffset = True
7127: stepName = "relation12.Offset"
7128: relation12.Offset = 0.0
7129: stepName = "relation12.NormalsAligned"
7130: relation12.NormalsAligned = True
7131: stepName = "helpers.CheckJoint"
7132: CheckJoint(relation12, "planar", 0.0, 0.0, True)
7133: stepName = "helpers.CheckAssembly"
7134: CheckAssembly(doc, 2, 2, 1)
            Case "A03b"
7136: stepName = "helpers.Dependency"
7137: filename1 = Dependency("P01a")
7138: stepName = "doc.Occurrences.AddByFilename"
7139: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7140: stepName = "helpers.ClearInitialRelations"
7141: ClearInitialRelations(occurrence2)
7142: stepName = "occurrence2.PutTransform"
7143: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7144: stepName = "doc.Relations3d.AddGround"
7145: ground3 = doc.Relations3d.AddGround(occurrence2)
7146: stepName = "helpers.Dependency"
7147: filename4 = Dependency("P02a")
7148: stepName = "doc.Occurrences.AddByFilename"
7149: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7150: stepName = "helpers.ClearInitialRelations"
7151: ClearInitialRelations(occurrence5)
7152: stepName = "occurrence5.PutTransform"
7153: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7154: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7155: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7156: stepName = "helpers.FaceAt"
7157: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
7158: stepName = "doc.CreateReference"
7159: reference8 = doc.CreateReference(occurrence5, face7)
7160: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7161: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7162: stepName = "helpers.FaceAt"
7163: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
7164: stepName = "doc.CreateReference"
7165: reference11 = doc.CreateReference(occurrence2, face10)
7166: stepName = "doc.Relations3d.AddPlanar"
7167: array117 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
7168: array118 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
7169: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array117, array118)
7170: stepName = "relation12.FixedOffset"
7171: relation12.FixedOffset = True
7172: stepName = "relation12.Offset"
7173: relation12.Offset = 0.005
7174: stepName = "relation12.NormalsAligned"
7175: relation12.NormalsAligned = True
7176: stepName = "helpers.CheckJoint"
7177: CheckJoint(relation12, "planar", 0.005, 0.0, True)
7178: stepName = "helpers.CheckAssembly"
7179: CheckAssembly(doc, 2, 2, 1)
            Case "A04a"
7181: stepName = "helpers.Dependency"
7182: filename1 = Dependency("P01a")
7183: stepName = "doc.Occurrences.AddByFilename"
7184: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7185: stepName = "helpers.ClearInitialRelations"
7186: ClearInitialRelations(occurrence2)
7187: stepName = "occurrence2.PutTransform"
7188: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7189: stepName = "doc.Relations3d.AddGround"
7190: ground3 = doc.Relations3d.AddGround(occurrence2)
7191: stepName = "helpers.Dependency"
7192: filename4 = Dependency("P02a")
7193: stepName = "doc.Occurrences.AddByFilename"
7194: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7195: stepName = "helpers.ClearInitialRelations"
7196: ClearInitialRelations(occurrence5)
7197: stepName = "occurrence5.PutTransform"
7198: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7199: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7200: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
7201: stepName = "helpers.FaceAt"
7202: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
7203: stepName = "doc.CreateReference"
7204: reference8 = doc.CreateReference(occurrence2, face7)
7205: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7206: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
7207: stepName = "helpers.FaceAt"
7208: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
7209: stepName = "doc.CreateReference"
7210: reference11 = doc.CreateReference(occurrence5, face10)
7211: stepName = "doc.Relations3d.AddAngular"
7212: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, occurrence2, occurrence5, 0.5235987755982988, True, True, True)
7213: stepName = "helpers.CheckJoint"
7214: CheckJoint(relation12, "angular", 0.0, 0.5235987755982988, False)
7215: stepName = "helpers.CheckAssembly"
7216: CheckAssembly(doc, 2, 2, 1)
            Case "A04b"
7218: stepName = "helpers.Dependency"
7219: filename1 = Dependency("P01a")
7220: stepName = "doc.Occurrences.AddByFilename"
7221: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7222: stepName = "helpers.ClearInitialRelations"
7223: ClearInitialRelations(occurrence2)
7224: stepName = "occurrence2.PutTransform"
7225: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7226: stepName = "doc.Relations3d.AddGround"
7227: ground3 = doc.Relations3d.AddGround(occurrence2)
7228: stepName = "helpers.Dependency"
7229: filename4 = Dependency("P02a")
7230: stepName = "doc.Occurrences.AddByFilename"
7231: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7232: stepName = "helpers.ClearInitialRelations"
7233: ClearInitialRelations(occurrence5)
7234: stepName = "occurrence5.PutTransform"
7235: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7236: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7237: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
7238: stepName = "helpers.FaceAt"
7239: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
7240: stepName = "doc.CreateReference"
7241: reference8 = doc.CreateReference(occurrence2, face7)
7242: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7243: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
7244: stepName = "helpers.FaceAt"
7245: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
7246: stepName = "doc.CreateReference"
7247: reference11 = doc.CreateReference(occurrence5, face10)
7248: stepName = "doc.Relations3d.AddAngular"
7249: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, occurrence2, occurrence5, 0.7853981633974483, True, True, True)
7250: stepName = "helpers.CheckJoint"
7251: CheckJoint(relation12, "angular", 0.0, 0.7853981633974483, False)
7252: stepName = "helpers.CheckAssembly"
7253: CheckAssembly(doc, 2, 2, 1)
            Case "A05a"
7255: stepName = "helpers.Dependency"
7256: filename1 = Dependency("P03a")
7257: stepName = "doc.Occurrences.AddByFilename"
7258: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7259: stepName = "helpers.ClearInitialRelations"
7260: ClearInitialRelations(occurrence2)
7261: stepName = "occurrence2.PutTransform"
7262: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7263: stepName = "doc.Relations3d.AddGround"
7264: ground3 = doc.Relations3d.AddGround(occurrence2)
7265: stepName = "helpers.Dependency"
7266: filename4 = Dependency("P16a")
7267: stepName = "doc.Occurrences.AddByFilename"
7268: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7269: stepName = "helpers.ClearInitialRelations"
7270: ClearInitialRelations(occurrence5)
7271: stepName = "occurrence5.PutTransform"
7272: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7273: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7274: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7275: stepName = "helpers.CurvedEdgeAt"
7276: edge7 = CurvedEdgeAt(componentmodel6, 0.0025, 0.0, 0.0, 0, 1, 0)
7277: stepName = "doc.CreateReference"
7278: reference8 = doc.CreateReference(occurrence5, edge7)
7279: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7280: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7281: stepName = "helpers.CurvedEdgeAt"
7282: edge10 = CurvedEdgeAt(componentmodel9, 0.0025, 0.0, 0.01, 0, 1, 0)
7283: stepName = "doc.CreateReference"
7284: reference11 = doc.CreateReference(occurrence2, edge10)
7285: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7286: componentmodel12 = occurrence5.OccurrenceDocument.Models.Item(1)
7287: stepName = "helpers.FaceAt"
7288: face13 = FaceAt(componentmodel12, 0.0025, 0.0, 0.0, 1, 0, 0)
7289: stepName = "doc.CreateReference"
7290: reference14 = doc.CreateReference(occurrence5, face13)
7291: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7292: componentmodel15 = occurrence2.OccurrenceDocument.Models.Item(1)
7293: stepName = "helpers.FaceAt"
7294: face16 = FaceAt(componentmodel15, 0.0025, 0.0, 0.01, -1, 0, 0)
7295: stepName = "doc.CreateReference"
7296: reference17 = doc.CreateReference(occurrence2, face16)
7297: stepName = "doc.Relations3d.AddAxial"
7298: axial18 = doc.Relations3d.AddAxial(reference14, reference17, False)
7299: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7300: componentmodel19 = occurrence5.OccurrenceDocument.Models.Item(1)
7301: stepName = "helpers.FaceAt"
7302: face20 = FaceAt(componentmodel19, 0.0025, 0.0, 0.0, 0, 0, -1)
7303: stepName = "doc.CreateReference"
7304: reference21 = doc.CreateReference(occurrence5, face20)
7305: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7306: componentmodel22 = occurrence2.OccurrenceDocument.Models.Item(1)
7307: stepName = "helpers.FaceAt"
7308: face23 = FaceAt(componentmodel22, 0.0025, 0.0, 0.01, 0, 0, 1)
7309: stepName = "doc.CreateReference"
7310: reference24 = doc.CreateReference(occurrence2, face23)
7311: stepName = "doc.Relations3d.AddPlanar"
7312: array119 = TypedArray("Double", New Object() {0.0025, 0.0, 0.0})
7313: array120 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
7314: relation25 = doc.Relations3d.AddPlanar(reference21, reference24, False, array119, array120)
7315: stepName = "relation25.FixedOffset"
7316: relation25.FixedOffset = True
7317: stepName = "relation25.Offset"
7318: relation25.Offset = 0.0
7319: stepName = "relation25.NormalsAligned"
7320: relation25.NormalsAligned = False
7321: stepName = "helpers.CheckJoint"
7322: CheckJoint(axial18, "axial", 0.0, 0.0, False)
7323: stepName = "helpers.CheckJoint"
7324: CheckJoint(relation25, "planar", 0.0, 0.0, False)
7325: stepName = "helpers.CheckAssembly"
7326: CheckAssembly(doc, 2, 3, 2)
            Case "A05b"
7328: stepName = "helpers.Dependency"
7329: filename1 = Dependency("P03a")
7330: stepName = "doc.Occurrences.AddByFilename"
7331: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7332: stepName = "helpers.ClearInitialRelations"
7333: ClearInitialRelations(occurrence2)
7334: stepName = "occurrence2.PutTransform"
7335: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7336: stepName = "doc.Relations3d.AddGround"
7337: ground3 = doc.Relations3d.AddGround(occurrence2)
7338: stepName = "helpers.Dependency"
7339: filename4 = Dependency("P16a")
7340: stepName = "doc.Occurrences.AddByFilename"
7341: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7342: stepName = "helpers.ClearInitialRelations"
7343: ClearInitialRelations(occurrence5)
7344: stepName = "occurrence5.PutTransform"
7345: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7346: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7347: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7348: stepName = "helpers.CurvedEdgeAt"
7349: edge7 = CurvedEdgeAt(componentmodel6, 0.0025, 0.0, 0.0, 0, 1, 0)
7350: stepName = "doc.CreateReference"
7351: reference8 = doc.CreateReference(occurrence5, edge7)
7352: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7353: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7354: stepName = "helpers.CurvedEdgeAt"
7355: edge10 = CurvedEdgeAt(componentmodel9, 0.0025, 0.0, 0.01, 0, 1, 0)
7356: stepName = "doc.CreateReference"
7357: reference11 = doc.CreateReference(occurrence2, edge10)
7358: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7359: componentmodel12 = occurrence5.OccurrenceDocument.Models.Item(1)
7360: stepName = "helpers.FaceAt"
7361: face13 = FaceAt(componentmodel12, 0.0025, 0.0, 0.0, 1, 0, 0)
7362: stepName = "doc.CreateReference"
7363: reference14 = doc.CreateReference(occurrence5, face13)
7364: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7365: componentmodel15 = occurrence2.OccurrenceDocument.Models.Item(1)
7366: stepName = "helpers.FaceAt"
7367: face16 = FaceAt(componentmodel15, 0.0025, 0.0, 0.01, -1, 0, 0)
7368: stepName = "doc.CreateReference"
7369: reference17 = doc.CreateReference(occurrence2, face16)
7370: stepName = "doc.Relations3d.AddAxial"
7371: axial18 = doc.Relations3d.AddAxial(reference14, reference17, False)
7372: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7373: componentmodel19 = occurrence5.OccurrenceDocument.Models.Item(1)
7374: stepName = "helpers.FaceAt"
7375: face20 = FaceAt(componentmodel19, 0.0025, 0.0, 0.0, 0, 0, -1)
7376: stepName = "doc.CreateReference"
7377: reference21 = doc.CreateReference(occurrence5, face20)
7378: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7379: componentmodel22 = occurrence2.OccurrenceDocument.Models.Item(1)
7380: stepName = "helpers.FaceAt"
7381: face23 = FaceAt(componentmodel22, 0.0025, 0.0, 0.01, 0, 0, 1)
7382: stepName = "doc.CreateReference"
7383: reference24 = doc.CreateReference(occurrence2, face23)
7384: stepName = "doc.Relations3d.AddPlanar"
7385: array121 = TypedArray("Double", New Object() {0.0025, 0.0, 0.0})
7386: array122 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
7387: relation25 = doc.Relations3d.AddPlanar(reference21, reference24, False, array121, array122)
7388: stepName = "relation25.FixedOffset"
7389: relation25.FixedOffset = True
7390: stepName = "relation25.Offset"
7391: relation25.Offset = 0.002
7392: stepName = "relation25.NormalsAligned"
7393: relation25.NormalsAligned = False
7394: stepName = "helpers.CheckJoint"
7395: CheckJoint(axial18, "axial", 0.0, 0.0, False)
7396: stepName = "helpers.CheckJoint"
7397: CheckJoint(relation25, "planar", 0.002, 0.0, False)
7398: stepName = "helpers.CheckAssembly"
7399: CheckAssembly(doc, 2, 3, 2)
            Case "A06a"
7401: stepName = "helpers.Dependency"
7402: filename1 = Dependency("P01a")
7403: stepName = "doc.Occurrences.AddByFilename"
7404: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7405: stepName = "helpers.ClearInitialRelations"
7406: ClearInitialRelations(occurrence2)
7407: stepName = "occurrence2.PutTransform"
7408: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7409: stepName = "doc.Relations3d.AddGround"
7410: ground3 = doc.Relations3d.AddGround(occurrence2)
7411: stepName = "helpers.Dependency"
7412: filename4 = Dependency("P16a")
7413: stepName = "doc.Occurrences.AddByFilename"
7414: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7415: stepName = "helpers.ClearInitialRelations"
7416: ClearInitialRelations(occurrence5)
7417: stepName = "occurrence5.PutTransform"
7418: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7419: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7420: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7421: stepName = "helpers.FaceAt"
7422: face7 = FaceAt(componentmodel6, 0.0025, 0.0, 0.01, 1, 0, 0)
7423: stepName = "doc.CreateReference"
7424: reference8 = doc.CreateReference(occurrence5, face7)
7425: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7426: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7427: stepName = "helpers.FaceAt"
7428: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
7429: stepName = "doc.CreateReference"
7430: reference11 = doc.CreateReference(occurrence2, face10)
7431: stepName = "doc.Relations3d.AddTangent"
7432: array123 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
7433: array124 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
7434: relation12 = doc.Relations3d.AddTangent(reference8, reference11, array123, array124, 0.0, True)
7435: stepName = "helpers.CheckJoint"
7436: CheckJoint(relation12, "tangent", 0.0, 0.0, False)
7437: stepName = "helpers.CheckAssembly"
7438: CheckAssembly(doc, 2, 2, 1)
            Case "A06b"
7440: stepName = "helpers.Dependency"
7441: filename1 = Dependency("P01a")
7442: stepName = "doc.Occurrences.AddByFilename"
7443: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7444: stepName = "helpers.ClearInitialRelations"
7445: ClearInitialRelations(occurrence2)
7446: stepName = "occurrence2.PutTransform"
7447: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7448: stepName = "doc.Relations3d.AddGround"
7449: ground3 = doc.Relations3d.AddGround(occurrence2)
7450: stepName = "helpers.Dependency"
7451: filename4 = Dependency("P16a")
7452: stepName = "doc.Occurrences.AddByFilename"
7453: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7454: stepName = "helpers.ClearInitialRelations"
7455: ClearInitialRelations(occurrence5)
7456: stepName = "occurrence5.PutTransform"
7457: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7458: stepName = "occurrence5.OccurrenceDocument.Models.Item"
7459: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
7460: stepName = "helpers.FaceAt"
7461: face7 = FaceAt(componentmodel6, 0.0025, 0.0, 0.01, 1, 0, 0)
7462: stepName = "doc.CreateReference"
7463: reference8 = doc.CreateReference(occurrence5, face7)
7464: stepName = "occurrence2.OccurrenceDocument.Models.Item"
7465: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
7466: stepName = "helpers.FaceAt"
7467: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
7468: stepName = "doc.CreateReference"
7469: reference11 = doc.CreateReference(occurrence2, face10)
7470: stepName = "doc.Relations3d.AddTangent"
7471: array125 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
7472: array126 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
7473: relation12 = doc.Relations3d.AddTangent(reference8, reference11, array125, array126, 0.0, False)
7474: stepName = "helpers.CheckJoint"
7475: CheckJoint(relation12, "tangent", 0.0, 0.0, False)
7476: stepName = "helpers.CheckAssembly"
7477: CheckAssembly(doc, 2, 2, 1)
            Case "A07a"
7479: stepName = "helpers.Dependency"
7480: filename1 = Dependency("P01a")
7481: stepName = "doc.Occurrences.AddByFilename"
7482: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7483: stepName = "helpers.ClearInitialRelations"
7484: ClearInitialRelations(occurrence2)
7485: stepName = "occurrence2.PutTransform"
7486: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7487: stepName = "doc.Relations3d.AddGround"
7488: ground3 = doc.Relations3d.AddGround(occurrence2)
7489: stepName = "helpers.Dependency"
7490: filename4 = Dependency("P02a")
7491: stepName = "doc.Occurrences.AddByFilename"
7492: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7493: stepName = "helpers.ClearInitialRelations"
7494: ClearInitialRelations(occurrence5)
7495: stepName = "occurrence5.PutTransform"
7496: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7497: stepName = "helpers.CheckAssembly"
7498: CheckAssembly(doc, 2, 1, 0)
            Case "A07b"
7500: stepName = "helpers.Dependency"
7501: filename1 = Dependency("P01a")
7502: stepName = "doc.Occurrences.AddByFilename"
7503: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7504: stepName = "helpers.ClearInitialRelations"
7505: ClearInitialRelations(occurrence2)
7506: stepName = "occurrence2.PutTransform"
7507: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7508: stepName = "doc.Relations3d.AddGround"
7509: ground3 = doc.Relations3d.AddGround(occurrence2)
7510: stepName = "helpers.Dependency"
7511: filename4 = Dependency("P02a")
7512: stepName = "doc.Occurrences.AddByFilename"
7513: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7514: stepName = "helpers.ClearInitialRelations"
7515: ClearInitialRelations(occurrence5)
7516: stepName = "occurrence5.PutTransform"
7517: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7518: stepName = "helpers.CheckAssembly"
7519: CheckAssembly(doc, 2, 1, 0)
            Case "A08a"
7521: stepName = "helpers.Dependency"
7522: filename1 = Dependency("P01a")
7523: stepName = "doc.Occurrences.AddByFilename"
7524: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7525: stepName = "helpers.ClearInitialRelations"
7526: ClearInitialRelations(occurrence2)
7527: stepName = "occurrence2.PutTransform"
7528: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7529: stepName = "doc.Relations3d.AddGround"
7530: ground3 = doc.Relations3d.AddGround(occurrence2)
7531: stepName = "helpers.Dependency"
7532: filename4 = Dependency("P02a")
7533: stepName = "doc.Occurrences.AddByFilename"
7534: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7535: stepName = "helpers.ClearInitialRelations"
7536: ClearInitialRelations(occurrence5)
7537: stepName = "occurrence5.PutTransform"
7538: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7539: stepName = "helpers.AssemblyState"
7540: array127 = TypedArray("Occurrence", New Object() {occurrence5})
7541: AssemblyState(doc, array127, "second", "master", True)
7542: stepName = "helpers.CheckAssembly"
7543: CheckAssembly(doc, 2, 1, 0)
            Case "A08b"
7545: stepName = "helpers.Dependency"
7546: filename1 = Dependency("P01a")
7547: stepName = "doc.Occurrences.AddByFilename"
7548: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7549: stepName = "helpers.ClearInitialRelations"
7550: ClearInitialRelations(occurrence2)
7551: stepName = "occurrence2.PutTransform"
7552: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7553: stepName = "doc.Relations3d.AddGround"
7554: ground3 = doc.Relations3d.AddGround(occurrence2)
7555: stepName = "helpers.Dependency"
7556: filename4 = Dependency("P02a")
7557: stepName = "doc.Occurrences.AddByFilename"
7558: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7559: stepName = "helpers.ClearInitialRelations"
7560: ClearInitialRelations(occurrence5)
7561: stepName = "occurrence5.PutTransform"
7562: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7563: stepName = "helpers.AssemblyState"
7564: array128 = TypedArray("Occurrence", New Object() {occurrence5})
7565: AssemblyState(doc, array128, "second", "second", True)
7566: stepName = "helpers.CheckAssembly"
7567: CheckAssembly(doc, 1, 1, 0)
            Case "A09a"
7569: stepName = "helpers.Dependency"
7570: filename1 = Dependency("P01a")
7571: stepName = "doc.Occurrences.AddByFilename"
7572: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7573: stepName = "helpers.ClearInitialRelations"
7574: ClearInitialRelations(occurrence2)
7575: stepName = "occurrence2.PutTransform"
7576: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7577: stepName = "doc.Relations3d.AddGround"
7578: ground3 = doc.Relations3d.AddGround(occurrence2)
7579: stepName = "helpers.Dependency"
7580: filename4 = Dependency("P02a")
7581: stepName = "doc.Occurrences.AddByFilename"
7582: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7583: stepName = "helpers.ClearInitialRelations"
7584: ClearInitialRelations(occurrence5)
7585: stepName = "occurrence5.PutTransform"
7586: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7587: stepName = "helpers.AssemblyState"
7588: array129 = TypedArray("Occurrence", New Object() {occurrence5})
7589: AssemblyState(doc, array129, "View1", "Default", False)
7590: stepName = "helpers.CheckAssembly"
7591: CheckAssembly(doc, 2, 1, 0)
            Case "A09b"
7593: stepName = "helpers.Dependency"
7594: filename1 = Dependency("P01a")
7595: stepName = "doc.Occurrences.AddByFilename"
7596: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7597: stepName = "helpers.ClearInitialRelations"
7598: ClearInitialRelations(occurrence2)
7599: stepName = "occurrence2.PutTransform"
7600: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7601: stepName = "doc.Relations3d.AddGround"
7602: ground3 = doc.Relations3d.AddGround(occurrence2)
7603: stepName = "helpers.Dependency"
7604: filename4 = Dependency("P02a")
7605: stepName = "doc.Occurrences.AddByFilename"
7606: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7607: stepName = "helpers.ClearInitialRelations"
7608: ClearInitialRelations(occurrence5)
7609: stepName = "occurrence5.PutTransform"
7610: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7611: stepName = "helpers.AssemblyState"
7612: array130 = TypedArray("Occurrence", New Object() {occurrence5})
7613: AssemblyState(doc, array130, "View1", "View1", False)
7614: stepName = "helpers.CheckAssembly"
7615: CheckAssembly(doc, 2, 1, 0)
            Case "A10a"
7617: stepName = "helpers.Dependency"
7618: filename1 = Dependency("P01a")
7619: stepName = "doc.Occurrences.AddByFilename"
7620: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7621: stepName = "helpers.ClearInitialRelations"
7622: ClearInitialRelations(occurrence2)
7623: stepName = "occurrence2.PutTransform"
7624: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7625: stepName = "doc.Relations3d.AddGround"
7626: ground3 = doc.Relations3d.AddGround(occurrence2)
7627: stepName = "helpers.Dependency"
7628: filename4 = Dependency("P02a")
7629: stepName = "doc.Occurrences.AddByFilename"
7630: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7631: stepName = "helpers.ClearInitialRelations"
7632: ClearInitialRelations(occurrence5)
7633: stepName = "occurrence5.PutTransform"
7634: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7635: stepName = "helpers.ApplyAppearance"
7636: ApplyAppearance(doc, occurrence2, "blue", "occurrence")
7637: stepName = "helpers.CheckAssembly"
7638: CheckAssembly(doc, 2, 1, 0)
            Case "A10b"
7640: stepName = "helpers.Dependency"
7641: filename1 = Dependency("P01a")
7642: stepName = "doc.Occurrences.AddByFilename"
7643: occurrence2 = doc.Occurrences.AddByFilename(filename1)
7644: stepName = "helpers.ClearInitialRelations"
7645: ClearInitialRelations(occurrence2)
7646: stepName = "occurrence2.PutTransform"
7647: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
7648: stepName = "doc.Relations3d.AddGround"
7649: ground3 = doc.Relations3d.AddGround(occurrence2)
7650: stepName = "helpers.Dependency"
7651: filename4 = Dependency("P02a")
7652: stepName = "doc.Occurrences.AddByFilename"
7653: occurrence5 = doc.Occurrences.AddByFilename(filename4)
7654: stepName = "helpers.ClearInitialRelations"
7655: ClearInitialRelations(occurrence5)
7656: stepName = "occurrence5.PutTransform"
7657: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
7658: stepName = "helpers.ApplyAppearance"
7659: ApplyAppearance(doc, occurrence2, "green", "occurrence")
7660: stepName = "helpers.CheckAssembly"
7661: CheckAssembly(doc, 2, 1, 0)
            Case "S08a"
7663: stepName = "helpers.BasePlane"
7664: plane1 = BasePlane(doc, "XZ")
7665: stepName = "doc.ProfileSets.Add"
7666: ps2 = doc.ProfileSets.Add()
7667: stepName = "ps2.Profiles.Add"
7668: profile3 = ps2.Profiles.Add(plane1)
7669: stepName = "profile3.Lines2d.AddBy2Points"
7670: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
7671: stepName = "profile3.Dimensions.Constraint"
7672: profile3.Dimensions.Constraint = False
7673: stepName = "profile3.Dimensions.AddLength"
7674: dimension5 = profile3.Dimensions.AddLength(line4)
7675: stepName = "profile3.Lines2d.AddBy2Points"
7676: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.03, 0), Coordinate(profile3, 0.05, 0.0, 0.03, 1))
7677: stepName = "profile3.Dimensions.Constraint"
7678: profile3.Dimensions.Constraint = False
7679: stepName = "profile3.Dimensions.AddLength"
7680: dimension7 = profile3.Dimensions.AddLength(line6)
7681: stepName = "profile3.Relations2d.AddKeypoint"
7682: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
7683: stepName = "profile3.Relations2d.AddFix"
7684: profile3.Relations2d.AddFix(line4)
7685: stepName = "profile3.End"
7686: validation8 = profile3.[End](12)
7687: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
7688: stepName = "profile3.Visible"
7689: profile3.Visible = False
7690: stepName = "doc.SetGlobalParameter"
7691: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7692: stepName = "doc.SetGlobalParameter"
7693: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7694: stepName = "doc.SetGlobalParameter"
7695: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7696: stepName = "helpers.BodyVolume"
7697: volume9 = BodyVolume(doc)
7698: stepName = "doc.Models.AddBaseContourFlange"
7699: model = InvokeTyped(doc.Models, "Models", "AddBaseContourFlange", New Object() {profile3, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igFinite"), ApiConstant("FeaturePropertyConstants", "igLeft"), 0.04, 0.001, 0.44, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7700: stepName = "helpers.CheckFeature"
7701: CheckFeature(doc, model, volume9, "add", "doc.Models.AddBaseContourFlange", True)
7702: stepName = "doc.Models.Item"
7703: model = doc.Models.Item(1)
7704: stepName = "helpers.CheckContourBase"
7705: CheckContourBase(doc, model, 0.05, 0.03, 0.04, 0.002, 0.001)
            Case "S08b"
7707: stepName = "helpers.BasePlane"
7708: plane1 = BasePlane(doc, "XZ")
7709: stepName = "doc.ProfileSets.Add"
7710: ps2 = doc.ProfileSets.Add()
7711: stepName = "ps2.Profiles.Add"
7712: profile3 = ps2.Profiles.Add(plane1)
7713: stepName = "profile3.Lines2d.AddBy2Points"
7714: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
7715: stepName = "profile3.Dimensions.Constraint"
7716: profile3.Dimensions.Constraint = False
7717: stepName = "profile3.Dimensions.AddLength"
7718: dimension5 = profile3.Dimensions.AddLength(line4)
7719: stepName = "profile3.Lines2d.AddBy2Points"
7720: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.03, 0), Coordinate(profile3, 0.05, 0.0, 0.03, 1))
7721: stepName = "profile3.Dimensions.Constraint"
7722: profile3.Dimensions.Constraint = False
7723: stepName = "profile3.Dimensions.AddLength"
7724: dimension7 = profile3.Dimensions.AddLength(line6)
7725: stepName = "profile3.Relations2d.AddKeypoint"
7726: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
7727: stepName = "profile3.Relations2d.AddFix"
7728: profile3.Relations2d.AddFix(line4)
7729: stepName = "profile3.End"
7730: validation8 = profile3.[End](12)
7731: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
7732: stepName = "profile3.Visible"
7733: profile3.Visible = False
7734: stepName = "doc.SetGlobalParameter"
7735: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7736: stepName = "doc.SetGlobalParameter"
7737: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7738: stepName = "doc.SetGlobalParameter"
7739: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7740: stepName = "helpers.BodyVolume"
7741: volume9 = BodyVolume(doc)
7742: stepName = "doc.Models.AddBaseContourFlange"
7743: model = InvokeTyped(doc.Models, "Models", "AddBaseContourFlange", New Object() {profile3, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igFinite"), ApiConstant("FeaturePropertyConstants", "igLeft"), 0.05, 0.001, 0.44, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7744: stepName = "helpers.CheckFeature"
7745: CheckFeature(doc, model, volume9, "add", "doc.Models.AddBaseContourFlange", True)
7746: stepName = "doc.Models.Item"
7747: model = doc.Models.Item(1)
7748: stepName = "helpers.CheckContourBase"
7749: CheckContourBase(doc, model, 0.05, 0.03, 0.05, 0.002, 0.001)
            Case "S11a"
7751: stepName = "helpers.BasePlane"
7752: plane1 = BasePlane(doc, "XY")
7753: stepName = "doc.ProfileSets.Add"
7754: ps2 = doc.ProfileSets.Add()
7755: stepName = "ps2.Profiles.Add"
7756: profile3 = ps2.Profiles.Add(plane1)
7757: stepName = "profile3.Lines2d.AddBy2Points"
7758: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7759: stepName = "profile3.Lines2d.AddBy2Points"
7760: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7761: stepName = "profile3.Lines2d.AddBy2Points"
7762: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7763: stepName = "profile3.Lines2d.AddBy2Points"
7764: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7765: stepName = "profile3.Relations2d.AddKeypoint"
7766: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7767: stepName = "profile3.Relations2d.AddKeypoint"
7768: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7769: stepName = "profile3.Relations2d.AddKeypoint"
7770: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7771: stepName = "profile3.Relations2d.AddKeypoint"
7772: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7773: stepName = "profile3.Relations2d.AddFix"
7774: profile3.Relations2d.AddFix(line4)
7775: stepName = "profile3.Relations2d.AddFix"
7776: profile3.Relations2d.AddFix(line6)
7777: stepName = "profile3.Dimensions.Constraint"
7778: profile3.Dimensions.Constraint = False
7779: stepName = "profile3.Dimensions.AddLength"
7780: dimension8 = profile3.Dimensions.AddLength(line4)
7781: stepName = "profile3.Dimensions.AddLength"
7782: dimension9 = profile3.Dimensions.AddLength(line5)
7783: stepName = "profile3.End"
7784: validation10 = profile3.[End](12)
7785: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7786: stepName = "profile3.Visible"
7787: profile3.Visible = False
7788: stepName = "doc.SetGlobalParameter"
7789: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7790: stepName = "doc.SetGlobalParameter"
7791: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7792: stepName = "doc.SetGlobalParameter"
7793: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7794: stepName = "helpers.BodyVolume"
7795: volume11 = BodyVolume(doc)
7796: stepName = "doc.Models.AddBaseTab"
7797: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7798: stepName = "helpers.CheckFeature"
7799: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7800: stepName = "helpers.EdgeAt"
7801: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
7802: stepName = "helpers.FlangeDiagnostic"
7803: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
7804: stepName = "helpers.BodyVolume"
7805: volume15 = BodyVolume(doc)
7806: stepName = "model.MultiEdgeFlanges.Add"
7807: array131 = TypedArray("Object", New Object() {edge12})
7808: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array131, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7809: stepName = "helpers.CheckFeature"
7810: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
7811: stepName = "helpers.FaceAt"
7812: face17 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
7813: stepName = "helpers.BendFace"
7814: bend18 = BendFace(model)
7815: stepName = "helpers.BodyVolume"
7816: volume19 = BodyVolume(doc)
7817: stepName = "model.Unbends.Add"
7818: unbend16 = InvokeTyped(model.Unbends, "Unbends", "Add", New Object() {face17, bend18})
7819: stepName = "helpers.CheckFeature"
7820: CheckFeature(doc, unbend16, volume19, "change", "model.Unbends.Add", False)
            Case "S11b"
7822: stepName = "helpers.BasePlane"
7823: plane1 = BasePlane(doc, "XY")
7824: stepName = "doc.ProfileSets.Add"
7825: ps2 = doc.ProfileSets.Add()
7826: stepName = "ps2.Profiles.Add"
7827: profile3 = ps2.Profiles.Add(plane1)
7828: stepName = "profile3.Lines2d.AddBy2Points"
7829: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7830: stepName = "profile3.Lines2d.AddBy2Points"
7831: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7832: stepName = "profile3.Lines2d.AddBy2Points"
7833: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7834: stepName = "profile3.Lines2d.AddBy2Points"
7835: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7836: stepName = "profile3.Relations2d.AddKeypoint"
7837: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7838: stepName = "profile3.Relations2d.AddKeypoint"
7839: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7840: stepName = "profile3.Relations2d.AddKeypoint"
7841: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7842: stepName = "profile3.Relations2d.AddKeypoint"
7843: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7844: stepName = "profile3.Relations2d.AddFix"
7845: profile3.Relations2d.AddFix(line4)
7846: stepName = "profile3.Relations2d.AddFix"
7847: profile3.Relations2d.AddFix(line6)
7848: stepName = "profile3.Dimensions.Constraint"
7849: profile3.Dimensions.Constraint = False
7850: stepName = "profile3.Dimensions.AddLength"
7851: dimension8 = profile3.Dimensions.AddLength(line4)
7852: stepName = "profile3.Dimensions.AddLength"
7853: dimension9 = profile3.Dimensions.AddLength(line5)
7854: stepName = "profile3.End"
7855: validation10 = profile3.[End](12)
7856: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7857: stepName = "profile3.Visible"
7858: profile3.Visible = False
7859: stepName = "doc.SetGlobalParameter"
7860: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7861: stepName = "doc.SetGlobalParameter"
7862: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7863: stepName = "doc.SetGlobalParameter"
7864: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7865: stepName = "helpers.BodyVolume"
7866: volume11 = BodyVolume(doc)
7867: stepName = "doc.Models.AddBaseTab"
7868: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7869: stepName = "helpers.CheckFeature"
7870: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7871: stepName = "helpers.EdgeAt"
7872: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
7873: stepName = "helpers.FlangeDiagnostic"
7874: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
7875: stepName = "helpers.BodyVolume"
7876: volume15 = BodyVolume(doc)
7877: stepName = "model.MultiEdgeFlanges.Add"
7878: array132 = TypedArray("Object", New Object() {edge12})
7879: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array132, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7880: stepName = "helpers.CheckFeature"
7881: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
7882: stepName = "helpers.FaceAt"
7883: face17 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
7884: stepName = "helpers.BendFace"
7885: bend18 = BendFace(model)
7886: stepName = "helpers.BodyVolume"
7887: volume19 = BodyVolume(doc)
7888: stepName = "model.Unbends.Add"
7889: unbend16 = InvokeTyped(model.Unbends, "Unbends", "Add", New Object() {face17, bend18})
7890: stepName = "helpers.CheckFeature"
7891: CheckFeature(doc, unbend16, volume19, "change", "model.Unbends.Add", False)
7892: stepName = "helpers.FlatBendFace"
7893: bend21 = FlatBendFace(model, 0.002)
7894: stepName = "helpers.BodyVolume"
7895: volume22 = BodyVolume(doc)
7896: stepName = "model.Rebends.Add"
7897: rebend20 = InvokeTyped(model.Rebends, "Rebends", "Add", New Object() {bend21})
7898: stepName = "helpers.CheckFeature"
7899: CheckFeature(doc, rebend20, volume22, "change", "model.Rebends.Add", False)
            Case "S12a"
7901: stepName = "helpers.BasePlane"
7902: plane1 = BasePlane(doc, "XY")
7903: stepName = "doc.ProfileSets.Add"
7904: ps2 = doc.ProfileSets.Add()
7905: stepName = "ps2.Profiles.Add"
7906: profile3 = ps2.Profiles.Add(plane1)
7907: stepName = "profile3.Lines2d.AddBy2Points"
7908: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
7909: stepName = "profile3.Lines2d.AddBy2Points"
7910: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
7911: stepName = "profile3.Lines2d.AddBy2Points"
7912: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
7913: stepName = "profile3.Lines2d.AddBy2Points"
7914: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
7915: stepName = "profile3.Relations2d.AddKeypoint"
7916: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7917: stepName = "profile3.Relations2d.AddKeypoint"
7918: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7919: stepName = "profile3.Relations2d.AddKeypoint"
7920: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7921: stepName = "profile3.Relations2d.AddKeypoint"
7922: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7923: stepName = "profile3.Relations2d.AddFix"
7924: profile3.Relations2d.AddFix(line4)
7925: stepName = "profile3.Relations2d.AddFix"
7926: profile3.Relations2d.AddFix(line6)
7927: stepName = "profile3.Dimensions.Constraint"
7928: profile3.Dimensions.Constraint = False
7929: stepName = "profile3.Dimensions.AddLength"
7930: dimension8 = profile3.Dimensions.AddLength(line4)
7931: stepName = "profile3.Dimensions.AddLength"
7932: dimension9 = profile3.Dimensions.AddLength(line5)
7933: stepName = "profile3.End"
7934: validation10 = profile3.[End](12)
7935: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7936: stepName = "profile3.Visible"
7937: profile3.Visible = False
7938: stepName = "doc.SetGlobalParameter"
7939: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
7940: stepName = "doc.SetGlobalParameter"
7941: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
7942: stepName = "doc.SetGlobalParameter"
7943: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
7944: stepName = "helpers.BodyVolume"
7945: volume11 = BodyVolume(doc)
7946: stepName = "doc.Models.AddBaseTab"
7947: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
7948: stepName = "helpers.CheckFeature"
7949: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
7950: stepName = "helpers.EdgeAt"
7951: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
7952: stepName = "helpers.FlangeDiagnostic"
7953: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
7954: stepName = "helpers.BodyVolume"
7955: volume15 = BodyVolume(doc)
7956: stepName = "model.MultiEdgeFlanges.Add"
7957: array133 = TypedArray("Object", New Object() {edge12})
7958: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array133, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
7959: stepName = "helpers.CheckFeature"
7960: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
7961: stepName = "helpers.FaceAt"
7962: face17 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
7963: stepName = "helpers.BendFace"
7964: bend18 = BendFace(model)
7965: stepName = "helpers.BodyVolume"
7966: volume19 = BodyVolume(doc)
7967: stepName = "model.Unbends.Add"
7968: unbend16 = InvokeTyped(model.Unbends, "Unbends", "Add", New Object() {face17, bend18})
7969: stepName = "helpers.CheckFeature"
7970: CheckFeature(doc, unbend16, volume19, "change", "model.Unbends.Add", False)
7971: stepName = "helpers.FaceAt"
7972: face20 = FaceAt(model, 0.05, 0.055, 0.002, 0, 0, 1)
7973: stepName = "doc.RefPlanes.AddParallelByDistance"
7974: plane21 = doc.RefPlanes.AddParallelByDistance(face20, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7975: stepName = "doc.ProfileSets.Add"
7976: ps22 = doc.ProfileSets.Add()
7977: stepName = "ps22.Profiles.Add"
7978: profile23 = ps22.Profiles.Add(plane21)
7979: stepName = "profile23.Lines2d.AddBy2Points"
7980: line24 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.04, 0.05, 0.002, 0), Coordinate(profile23, 0.04, 0.05, 0.002, 1), Coordinate(profile23, 0.06, 0.05, 0.002, 0), Coordinate(profile23, 0.06, 0.05, 0.002, 1))
7981: stepName = "profile23.Lines2d.AddBy2Points"
7982: line25 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.06, 0.05, 0.002, 0), Coordinate(profile23, 0.06, 0.05, 0.002, 1), Coordinate(profile23, 0.06, 0.066, 0.002, 0), Coordinate(profile23, 0.06, 0.066, 0.002, 1))
7983: stepName = "profile23.Lines2d.AddBy2Points"
7984: line26 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.06, 0.066, 0.002, 0), Coordinate(profile23, 0.06, 0.066, 0.002, 1), Coordinate(profile23, 0.04, 0.066, 0.002, 0), Coordinate(profile23, 0.04, 0.066, 0.002, 1))
7985: stepName = "profile23.Lines2d.AddBy2Points"
7986: line27 = profile23.Lines2d.AddBy2Points(Coordinate(profile23, 0.04, 0.066, 0.002, 0), Coordinate(profile23, 0.04, 0.066, 0.002, 1), Coordinate(profile23, 0.04, 0.05, 0.002, 0), Coordinate(profile23, 0.04, 0.05, 0.002, 1))
7987: stepName = "profile23.Relations2d.AddKeypoint"
7988: profile23.Relations2d.AddKeypoint(line24, 1, line25, 0)
7989: stepName = "profile23.Relations2d.AddKeypoint"
7990: profile23.Relations2d.AddKeypoint(line25, 1, line26, 0)
7991: stepName = "profile23.Relations2d.AddKeypoint"
7992: profile23.Relations2d.AddKeypoint(line26, 1, line27, 0)
7993: stepName = "profile23.Relations2d.AddKeypoint"
7994: profile23.Relations2d.AddKeypoint(line27, 1, line24, 0)
7995: stepName = "profile23.Relations2d.AddFix"
7996: profile23.Relations2d.AddFix(line24)
7997: stepName = "profile23.Relations2d.AddFix"
7998: profile23.Relations2d.AddFix(line26)
7999: stepName = "profile23.Dimensions.Constraint"
8000: profile23.Dimensions.Constraint = False
8001: stepName = "profile23.Dimensions.AddLength"
8002: dimension28 = profile23.Dimensions.AddLength(line24)
8003: stepName = "profile23.Dimensions.AddLength"
8004: dimension29 = profile23.Dimensions.AddLength(line25)
8005: stepName = "profile23.End"
8006: validation30 = profile23.[End](12)
8007: If CInt(validation30) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation30))
8008: stepName = "profile23.Visible"
8009: profile23.Visible = False
8010: stepName = "helpers.BodyVolume"
8011: volume32 = BodyVolume(doc)
8012: stepName = "model.ExtrudedCutouts.AddThroughAll"
8013: feature31 = model.ExtrudedCutouts.AddThroughAll(profile23, 1, PlaneSide(plane21, 2, 1))
8014: stepName = "helpers.CheckFeature"
8015: CheckFeature(doc, feature31, volume32, "change", "model.ExtrudedCutouts.AddThroughAll", False)
8016: stepName = "helpers.FlatBendFace"
8017: bend34 = FlatBendFace(model, 0.002)
8018: stepName = "helpers.BodyVolume"
8019: volume35 = BodyVolume(doc)
8020: stepName = "model.Rebends.Add"
8021: rebend33 = InvokeTyped(model.Rebends, "Rebends", "Add", New Object() {bend34})
8022: stepName = "helpers.CheckFeature"
8023: CheckFeature(doc, rebend33, volume35, "change", "model.Rebends.Add", False)
            Case "S14a"
8025: stepName = "helpers.BasePlane"
8026: plane1 = BasePlane(doc, "XY")
8027: stepName = "doc.ProfileSets.Add"
8028: ps2 = doc.ProfileSets.Add()
8029: stepName = "ps2.Profiles.Add"
8030: profile3 = ps2.Profiles.Add(plane1)
8031: stepName = "profile3.Lines2d.AddBy2Points"
8032: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
8033: stepName = "profile3.Lines2d.AddBy2Points"
8034: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
8035: stepName = "profile3.Lines2d.AddBy2Points"
8036: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
8037: stepName = "profile3.Lines2d.AddBy2Points"
8038: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
8039: stepName = "profile3.Relations2d.AddKeypoint"
8040: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8041: stepName = "profile3.Relations2d.AddKeypoint"
8042: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8043: stepName = "profile3.Relations2d.AddKeypoint"
8044: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8045: stepName = "profile3.Relations2d.AddKeypoint"
8046: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8047: stepName = "profile3.Relations2d.AddFix"
8048: profile3.Relations2d.AddFix(line4)
8049: stepName = "profile3.Relations2d.AddFix"
8050: profile3.Relations2d.AddFix(line6)
8051: stepName = "profile3.Dimensions.Constraint"
8052: profile3.Dimensions.Constraint = False
8053: stepName = "profile3.Dimensions.AddLength"
8054: dimension8 = profile3.Dimensions.AddLength(line4)
8055: stepName = "profile3.Dimensions.AddLength"
8056: dimension9 = profile3.Dimensions.AddLength(line5)
8057: stepName = "profile3.End"
8058: validation10 = profile3.[End](12)
8059: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
8060: stepName = "profile3.Visible"
8061: profile3.Visible = False
8062: stepName = "doc.SetGlobalParameter"
8063: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
8064: stepName = "doc.SetGlobalParameter"
8065: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
8066: stepName = "doc.SetGlobalParameter"
8067: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
8068: stepName = "helpers.BodyVolume"
8069: volume11 = BodyVolume(doc)
8070: stepName = "doc.Models.AddBaseTab"
8071: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
8072: stepName = "helpers.CheckFeature"
8073: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
8074: stepName = "helpers.EdgeAt"
8075: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
8076: stepName = "helpers.FlangeDiagnostic"
8077: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
8078: stepName = "helpers.BodyVolume"
8079: volume15 = BodyVolume(doc)
8080: stepName = "model.MultiEdgeFlanges.Add"
8081: array134 = TypedArray("Object", New Object() {edge12})
8082: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array134, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
8083: stepName = "helpers.CheckFeature"
8084: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
8085: stepName = "helpers.BasePlane"
8086: plane16 = BasePlane(doc, "XZ")
8087: stepName = "doc.RefPlanes.AddParallelByDistance"
8088: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 1, 2))
8089: stepName = "helpers.BasePlane"
8090: plane18 = BasePlane(doc, "XZ")
8091: stepName = "doc.RefPlanes.AddParallelByDistance"
8092: plane19 = doc.RefPlanes.AddParallelByDistance(plane18, 0.03, PlaneSide(plane18, 1, 2))
8093: stepName = "helpers.BodyVolume"
8094: volume21 = BodyVolume(doc)
8095: stepName = "model.MirrorCopies.Add"
8096: array135 = TypedArray("MultiEdgeFlange", New Object() {flange14})
8097: mirror20 = model.MirrorCopies.Add(plane19, 1, array135)
8098: stepName = "helpers.CheckFeature"
8099: CheckFeature(doc, mirror20, volume21, "change", "model.MirrorCopies.Add", False)
            Case "S15a"
8101: stepName = "helpers.BasePlane"
8102: plane1 = BasePlane(doc, "XY")
8103: stepName = "doc.ProfileSets.Add"
8104: ps2 = doc.ProfileSets.Add()
8105: stepName = "ps2.Profiles.Add"
8106: profile3 = ps2.Profiles.Add(plane1)
8107: stepName = "profile3.Lines2d.AddBy2Points"
8108: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
8109: stepName = "profile3.Lines2d.AddBy2Points"
8110: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
8111: stepName = "profile3.Lines2d.AddBy2Points"
8112: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
8113: stepName = "profile3.Lines2d.AddBy2Points"
8114: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
8115: stepName = "profile3.Relations2d.AddKeypoint"
8116: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8117: stepName = "profile3.Relations2d.AddKeypoint"
8118: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8119: stepName = "profile3.Relations2d.AddKeypoint"
8120: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8121: stepName = "profile3.Relations2d.AddKeypoint"
8122: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8123: stepName = "profile3.Relations2d.AddFix"
8124: profile3.Relations2d.AddFix(line4)
8125: stepName = "profile3.Relations2d.AddFix"
8126: profile3.Relations2d.AddFix(line6)
8127: stepName = "profile3.Dimensions.Constraint"
8128: profile3.Dimensions.Constraint = False
8129: stepName = "profile3.Dimensions.AddLength"
8130: dimension8 = profile3.Dimensions.AddLength(line4)
8131: stepName = "profile3.Dimensions.AddLength"
8132: dimension9 = profile3.Dimensions.AddLength(line5)
8133: stepName = "profile3.End"
8134: validation10 = profile3.[End](12)
8135: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
8136: stepName = "profile3.Visible"
8137: profile3.Visible = False
8138: stepName = "doc.SetGlobalParameter"
8139: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
8140: stepName = "doc.SetGlobalParameter"
8141: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
8142: stepName = "doc.SetGlobalParameter"
8143: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
8144: stepName = "helpers.BodyVolume"
8145: volume11 = BodyVolume(doc)
8146: stepName = "doc.Models.AddBaseTab"
8147: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
8148: stepName = "helpers.CheckFeature"
8149: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
8150: stepName = "helpers.EdgeAt"
8151: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
8152: stepName = "helpers.EdgeAt"
8153: edge13 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
8154: stepName = "helpers.BodyVolume"
8155: volume15 = BodyVolume(doc)
8156: stepName = "model.Rounds.Add"
8157: array136 = TypedArray("Edge", New Object() {edge12, edge13})
8158: array137 = TypedArray("Double", New Object() {0.003, 0.003})
8159: round14 = model.Rounds.Add(2, array136, array137)
8160: stepName = "helpers.CheckFeature"
8161: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "S15b"
8163: stepName = "helpers.BasePlane"
8164: plane1 = BasePlane(doc, "XY")
8165: stepName = "doc.ProfileSets.Add"
8166: ps2 = doc.ProfileSets.Add()
8167: stepName = "ps2.Profiles.Add"
8168: profile3 = ps2.Profiles.Add(plane1)
8169: stepName = "profile3.Lines2d.AddBy2Points"
8170: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
8171: stepName = "profile3.Lines2d.AddBy2Points"
8172: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
8173: stepName = "profile3.Lines2d.AddBy2Points"
8174: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
8175: stepName = "profile3.Lines2d.AddBy2Points"
8176: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
8177: stepName = "profile3.Relations2d.AddKeypoint"
8178: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8179: stepName = "profile3.Relations2d.AddKeypoint"
8180: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8181: stepName = "profile3.Relations2d.AddKeypoint"
8182: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8183: stepName = "profile3.Relations2d.AddKeypoint"
8184: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8185: stepName = "profile3.Relations2d.AddFix"
8186: profile3.Relations2d.AddFix(line4)
8187: stepName = "profile3.Relations2d.AddFix"
8188: profile3.Relations2d.AddFix(line6)
8189: stepName = "profile3.Dimensions.Constraint"
8190: profile3.Dimensions.Constraint = False
8191: stepName = "profile3.Dimensions.AddLength"
8192: dimension8 = profile3.Dimensions.AddLength(line4)
8193: stepName = "profile3.Dimensions.AddLength"
8194: dimension9 = profile3.Dimensions.AddLength(line5)
8195: stepName = "profile3.End"
8196: validation10 = profile3.[End](12)
8197: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
8198: stepName = "profile3.Visible"
8199: profile3.Visible = False
8200: stepName = "doc.SetGlobalParameter"
8201: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
8202: stepName = "doc.SetGlobalParameter"
8203: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
8204: stepName = "doc.SetGlobalParameter"
8205: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
8206: stepName = "helpers.BodyVolume"
8207: volume11 = BodyVolume(doc)
8208: stepName = "doc.Models.AddBaseTab"
8209: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
8210: stepName = "helpers.CheckFeature"
8211: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
8212: stepName = "helpers.EdgeAt"
8213: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
8214: stepName = "helpers.EdgeAt"
8215: edge13 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
8216: stepName = "helpers.BodyVolume"
8217: volume15 = BodyVolume(doc)
8218: stepName = "model.Rounds.Add"
8219: array138 = TypedArray("Edge", New Object() {edge12, edge13})
8220: array139 = TypedArray("Double", New Object() {0.003, 0.003})
8221: round14 = model.Rounds.Add(2, array138, array139)
8222: stepName = "helpers.CheckFeature"
8223: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
8224: stepName = "helpers.FaceAt"
8225: face16 = FaceAt(model, 0.05, 0.03, 0.002, 0, 0, 1)
8226: stepName = "doc.RefPlanes.AddParallelByDistance"
8227: plane17 = doc.RefPlanes.AddParallelByDistance(face16, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
8228: stepName = "doc.ProfileSets.Add"
8229: ps18 = doc.ProfileSets.Add()
8230: stepName = "ps18.Profiles.Add"
8231: profile19 = ps18.Profiles.Add(plane17)
8232: stepName = "profile19.Lines2d.AddBy2Points"
8233: line20 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, -0.005, 0.05, 0.002, 0), Coordinate(profile19, -0.005, 0.05, 0.002, 1), Coordinate(profile19, 0.01, 0.05, 0.002, 0), Coordinate(profile19, 0.01, 0.05, 0.002, 1))
8234: stepName = "profile19.Lines2d.AddBy2Points"
8235: line21 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, 0.01, 0.05, 0.002, 0), Coordinate(profile19, 0.01, 0.05, 0.002, 1), Coordinate(profile19, 0.01, 0.065, 0.002, 0), Coordinate(profile19, 0.01, 0.065, 0.002, 1))
8236: stepName = "profile19.Lines2d.AddBy2Points"
8237: line22 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, 0.01, 0.065, 0.002, 0), Coordinate(profile19, 0.01, 0.065, 0.002, 1), Coordinate(profile19, -0.005, 0.065, 0.002, 0), Coordinate(profile19, -0.005, 0.065, 0.002, 1))
8238: stepName = "profile19.Lines2d.AddBy2Points"
8239: line23 = profile19.Lines2d.AddBy2Points(Coordinate(profile19, -0.005, 0.065, 0.002, 0), Coordinate(profile19, -0.005, 0.065, 0.002, 1), Coordinate(profile19, -0.005, 0.05, 0.002, 0), Coordinate(profile19, -0.005, 0.05, 0.002, 1))
8240: stepName = "profile19.Relations2d.AddKeypoint"
8241: profile19.Relations2d.AddKeypoint(line20, 1, line21, 0)
8242: stepName = "profile19.Relations2d.AddKeypoint"
8243: profile19.Relations2d.AddKeypoint(line21, 1, line22, 0)
8244: stepName = "profile19.Relations2d.AddKeypoint"
8245: profile19.Relations2d.AddKeypoint(line22, 1, line23, 0)
8246: stepName = "profile19.Relations2d.AddKeypoint"
8247: profile19.Relations2d.AddKeypoint(line23, 1, line20, 0)
8248: stepName = "profile19.Relations2d.AddFix"
8249: profile19.Relations2d.AddFix(line20)
8250: stepName = "profile19.Relations2d.AddFix"
8251: profile19.Relations2d.AddFix(line22)
8252: stepName = "profile19.Dimensions.Constraint"
8253: profile19.Dimensions.Constraint = False
8254: stepName = "profile19.Dimensions.AddLength"
8255: dimension24 = profile19.Dimensions.AddLength(line20)
8256: stepName = "profile19.Dimensions.AddLength"
8257: dimension25 = profile19.Dimensions.AddLength(line21)
8258: stepName = "profile19.End"
8259: validation26 = profile19.[End](12)
8260: If CInt(validation26) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation26))
8261: stepName = "profile19.Visible"
8262: profile19.Visible = False
8263: stepName = "helpers.BodyVolume"
8264: volume28 = BodyVolume(doc)
8265: stepName = "model.ExtrudedCutouts.AddThroughAll"
8266: feature27 = model.ExtrudedCutouts.AddThroughAll(profile19, 1, PlaneSide(plane17, 2, 1))
8267: stepName = "helpers.CheckFeature"
8268: CheckFeature(doc, feature27, volume28, "change", "model.ExtrudedCutouts.AddThroughAll", False)
            Case "X01a"
8270: stepName = "helpers.BasePlane"
8271: plane1 = BasePlane(doc, "XY")
8272: stepName = "doc.ProfileSets.Add"
8273: ps2 = doc.ProfileSets.Add()
8274: stepName = "ps2.Profiles.Add"
8275: profile3 = ps2.Profiles.Add(plane1)
8276: stepName = "profile3.Lines2d.AddBy2Points"
8277: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
8278: stepName = "profile3.Lines2d.AddBy2Points"
8279: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
8280: stepName = "profile3.Lines2d.AddBy2Points"
8281: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1))
8282: stepName = "profile3.Lines2d.AddBy2Points"
8283: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
8284: stepName = "profile3.Relations2d.AddKeypoint"
8285: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8286: stepName = "profile3.Relations2d.AddKeypoint"
8287: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8288: stepName = "profile3.Relations2d.AddKeypoint"
8289: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8290: stepName = "profile3.Relations2d.AddKeypoint"
8291: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8292: stepName = "profile3.Relations2d.AddFix"
8293: profile3.Relations2d.AddFix(line4)
8294: stepName = "profile3.Relations2d.AddFix"
8295: profile3.Relations2d.AddFix(line6)
8296: stepName = "profile3.Dimensions.Constraint"
8297: profile3.Dimensions.Constraint = False
8298: stepName = "profile3.Dimensions.AddLength"
8299: dimension8 = profile3.Dimensions.AddLength(line4)
8300: stepName = "profile3.Dimensions.AddLength"
8301: dimension9 = profile3.Dimensions.AddLength(line5)
8302: stepName = "profile3.Lines2d.AddBy2Points"
8303: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
8304: stepName = "profile3.Lines2d.AddBy2Points"
8305: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
8306: stepName = "profile3.Lines2d.AddBy2Points"
8307: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
8308: stepName = "profile3.Lines2d.AddBy2Points"
8309: line13 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
8310: stepName = "profile3.Relations2d.AddKeypoint"
8311: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
8312: stepName = "profile3.Relations2d.AddKeypoint"
8313: profile3.Relations2d.AddKeypoint(line11, 1, line12, 0)
8314: stepName = "profile3.Relations2d.AddKeypoint"
8315: profile3.Relations2d.AddKeypoint(line12, 1, line13, 0)
8316: stepName = "profile3.Relations2d.AddKeypoint"
8317: profile3.Relations2d.AddKeypoint(line13, 1, line10, 0)
8318: stepName = "profile3.Relations2d.AddFix"
8319: profile3.Relations2d.AddFix(line10)
8320: stepName = "profile3.Relations2d.AddFix"
8321: profile3.Relations2d.AddFix(line12)
8322: stepName = "profile3.Dimensions.Constraint"
8323: profile3.Dimensions.Constraint = False
8324: stepName = "profile3.Dimensions.AddLength"
8325: dimension14 = profile3.Dimensions.AddLength(line10)
8326: stepName = "profile3.Dimensions.AddLength"
8327: dimension15 = profile3.Dimensions.AddLength(line11)
8328: stepName = "profile3.End"
8329: validation16 = profile3.[End](1)
8330: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
8331: stepName = "profile3.Visible"
8332: profile3.Visible = False
8333: stepName = "helpers.BodyVolume"
8334: volume17 = BodyVolume(doc)
8335: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8336: array140 = TypedArray("Profile", New Object() {profile3})
8337: model = doc.Models.AddFiniteExtrudedProtrusion(1, array140, PlaneSide(plane1, 2, 2), 0.005)
8338: stepName = "helpers.CheckFeature"
8339: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8340: stepName = "model.ExtrudedProtrusions.Item"
8341: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "X01b"
8343: stepName = "helpers.BasePlane"
8344: plane1 = BasePlane(doc, "XY")
8345: stepName = "doc.ProfileSets.Add"
8346: ps2 = doc.ProfileSets.Add()
8347: stepName = "ps2.Profiles.Add"
8348: profile3 = ps2.Profiles.Add(plane1)
8349: stepName = "profile3.Lines2d.AddBy2Points"
8350: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
8351: stepName = "profile3.Lines2d.AddBy2Points"
8352: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
8353: stepName = "profile3.Lines2d.AddBy2Points"
8354: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1))
8355: stepName = "profile3.Lines2d.AddBy2Points"
8356: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
8357: stepName = "profile3.Relations2d.AddKeypoint"
8358: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8359: stepName = "profile3.Relations2d.AddKeypoint"
8360: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8361: stepName = "profile3.Relations2d.AddKeypoint"
8362: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8363: stepName = "profile3.Relations2d.AddKeypoint"
8364: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8365: stepName = "profile3.Relations2d.AddFix"
8366: profile3.Relations2d.AddFix(line4)
8367: stepName = "profile3.Relations2d.AddFix"
8368: profile3.Relations2d.AddFix(line6)
8369: stepName = "profile3.Dimensions.Constraint"
8370: profile3.Dimensions.Constraint = False
8371: stepName = "profile3.Dimensions.AddLength"
8372: dimension8 = profile3.Dimensions.AddLength(line4)
8373: stepName = "profile3.Dimensions.AddLength"
8374: dimension9 = profile3.Dimensions.AddLength(line5)
8375: stepName = "profile3.Lines2d.AddBy2Points"
8376: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
8377: stepName = "profile3.Lines2d.AddBy2Points"
8378: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
8379: stepName = "profile3.Lines2d.AddBy2Points"
8380: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
8381: stepName = "profile3.Lines2d.AddBy2Points"
8382: line13 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
8383: stepName = "profile3.Relations2d.AddKeypoint"
8384: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
8385: stepName = "profile3.Relations2d.AddKeypoint"
8386: profile3.Relations2d.AddKeypoint(line11, 1, line12, 0)
8387: stepName = "profile3.Relations2d.AddKeypoint"
8388: profile3.Relations2d.AddKeypoint(line12, 1, line13, 0)
8389: stepName = "profile3.Relations2d.AddKeypoint"
8390: profile3.Relations2d.AddKeypoint(line13, 1, line10, 0)
8391: stepName = "profile3.Relations2d.AddFix"
8392: profile3.Relations2d.AddFix(line10)
8393: stepName = "profile3.Relations2d.AddFix"
8394: profile3.Relations2d.AddFix(line12)
8395: stepName = "profile3.Dimensions.Constraint"
8396: profile3.Dimensions.Constraint = False
8397: stepName = "profile3.Dimensions.AddLength"
8398: dimension14 = profile3.Dimensions.AddLength(line10)
8399: stepName = "profile3.Dimensions.AddLength"
8400: dimension15 = profile3.Dimensions.AddLength(line11)
8401: stepName = "profile3.End"
8402: validation16 = profile3.[End](1)
8403: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
8404: stepName = "profile3.Visible"
8405: profile3.Visible = False
8406: stepName = "helpers.BodyVolume"
8407: volume17 = BodyVolume(doc)
8408: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8409: array141 = TypedArray("Profile", New Object() {profile3})
8410: model = doc.Models.AddFiniteExtrudedProtrusion(1, array141, PlaneSide(plane1, 2, 2), 0.005)
8411: stepName = "helpers.CheckFeature"
8412: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8413: stepName = "model.ExtrudedProtrusions.Item"
8414: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "X01c"
8416: stepName = "helpers.BasePlane"
8417: plane1 = BasePlane(doc, "XY")
8418: stepName = "doc.ProfileSets.Add"
8419: ps2 = doc.ProfileSets.Add()
8420: stepName = "ps2.Profiles.Add"
8421: profile3 = ps2.Profiles.Add(plane1)
8422: stepName = "profile3.Lines2d.AddBy2Points"
8423: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
8424: stepName = "profile3.Lines2d.AddBy2Points"
8425: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
8426: stepName = "profile3.Lines2d.AddBy2Points"
8427: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
8428: stepName = "profile3.Lines2d.AddBy2Points"
8429: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
8430: stepName = "profile3.Relations2d.AddKeypoint"
8431: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8432: stepName = "profile3.Relations2d.AddKeypoint"
8433: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8434: stepName = "profile3.Relations2d.AddKeypoint"
8435: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8436: stepName = "profile3.Relations2d.AddKeypoint"
8437: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8438: stepName = "profile3.Relations2d.AddFix"
8439: profile3.Relations2d.AddFix(line4)
8440: stepName = "profile3.Relations2d.AddFix"
8441: profile3.Relations2d.AddFix(line6)
8442: stepName = "profile3.End"
8443: validation8 = profile3.[End](1)
8444: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
8445: stepName = "profile3.Visible"
8446: profile3.Visible = False
8447: stepName = "helpers.BodyVolume"
8448: volume9 = BodyVolume(doc)
8449: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8450: array142 = TypedArray("Profile", New Object() {profile3})
8451: model = doc.Models.AddFiniteExtrudedProtrusion(1, array142, PlaneSide(plane1, 2, 2), 0.005)
8452: stepName = "helpers.CheckFeature"
8453: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8454: stepName = "model.ExtrudedProtrusions.Item"
8455: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X02a"
8457: stepName = "helpers.BasePlane"
8458: plane1 = BasePlane(doc, "XY")
8459: stepName = "doc.ProfileSets.Add"
8460: ps2 = doc.ProfileSets.Add()
8461: stepName = "ps2.Profiles.Add"
8462: profile3 = ps2.Profiles.Add(plane1)
8463: stepName = "profile3.Lines2d.AddBy2Points"
8464: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1))
8465: stepName = "profile3.Lines2d.AddBy2Points"
8466: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1))
8467: stepName = "profile3.Lines2d.AddBy2Points"
8468: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1))
8469: stepName = "profile3.Lines2d.AddBy2Points"
8470: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1))
8471: stepName = "profile3.Relations2d.AddKeypoint"
8472: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8473: stepName = "profile3.Relations2d.AddKeypoint"
8474: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8475: stepName = "profile3.Relations2d.AddKeypoint"
8476: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8477: stepName = "profile3.Relations2d.AddKeypoint"
8478: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8479: stepName = "profile3.Relations2d.AddFix"
8480: profile3.Relations2d.AddFix(line4)
8481: stepName = "profile3.Relations2d.AddFix"
8482: profile3.Relations2d.AddFix(line6)
8483: stepName = "profile3.Dimensions.Constraint"
8484: profile3.Dimensions.Constraint = False
8485: stepName = "profile3.Dimensions.AddLength"
8486: dimension8 = profile3.Dimensions.AddLength(line4)
8487: stepName = "profile3.Dimensions.AddLength"
8488: dimension9 = profile3.Dimensions.AddLength(line5)
8489: stepName = "profile3.Circles2d.AddByCenterRadius"
8490: circle10 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.005)
8491: stepName = "profile3.Relations2d.AddFix"
8492: profile3.Relations2d.AddFix(circle10)
8493: stepName = "profile3.Dimensions.Constraint"
8494: profile3.Dimensions.Constraint = False
8495: stepName = "profile3.Dimensions.AddCircularDiameter"
8496: dimension11 = profile3.Dimensions.AddCircularDiameter(circle10)
8497: stepName = "profile3.End"
8498: validation12 = profile3.[End](8193)
8499: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
8500: stepName = "profile3.Visible"
8501: profile3.Visible = False
8502: stepName = "helpers.BodyVolume"
8503: volume13 = BodyVolume(doc)
8504: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8505: array143 = TypedArray("Profile", New Object() {profile3})
8506: model = doc.Models.AddFiniteExtrudedProtrusion(1, array143, PlaneSide(plane1, 2, 2), 0.005)
8507: stepName = "helpers.CheckFeature"
8508: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8509: stepName = "model.ExtrudedProtrusions.Item"
8510: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X02b"
8512: stepName = "helpers.BasePlane"
8513: plane1 = BasePlane(doc, "XY")
8514: stepName = "doc.ProfileSets.Add"
8515: ps2 = doc.ProfileSets.Add()
8516: stepName = "ps2.Profiles.Add"
8517: profile3 = ps2.Profiles.Add(plane1)
8518: stepName = "profile3.Circles2d.AddByCenterRadius"
8519: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.005)
8520: stepName = "profile3.Relations2d.AddFix"
8521: profile3.Relations2d.AddFix(circle4)
8522: stepName = "profile3.End"
8523: validation5 = profile3.[End](1)
8524: If CInt(validation5) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation5))
8525: stepName = "profile3.Visible"
8526: profile3.Visible = False
8527: stepName = "helpers.BodyVolume"
8528: volume6 = BodyVolume(doc)
8529: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8530: array144 = TypedArray("Profile", New Object() {profile3})
8531: model = doc.Models.AddFiniteExtrudedProtrusion(1, array144, PlaneSide(plane1, 2, 2), 0.005)
8532: stepName = "helpers.CheckFeature"
8533: CheckFeature(doc, model, volume6, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8534: stepName = "model.ExtrudedProtrusions.Item"
8535: feature7 = model.ExtrudedProtrusions.Item(1)
            Case "X02c"
8537: stepName = "helpers.BasePlane"
8538: plane1 = BasePlane(doc, "XY")
8539: stepName = "doc.ProfileSets.Add"
8540: ps2 = doc.ProfileSets.Add()
8541: stepName = "ps2.Profiles.Add"
8542: profile3 = ps2.Profiles.Add(plane1)
8543: stepName = "profile3.Lines2d.AddBy2Points"
8544: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1))
8545: stepName = "profile3.Lines2d.AddBy2Points"
8546: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1))
8547: stepName = "profile3.Lines2d.AddBy2Points"
8548: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1))
8549: stepName = "profile3.Lines2d.AddBy2Points"
8550: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1))
8551: stepName = "profile3.Relations2d.AddKeypoint"
8552: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8553: stepName = "profile3.Relations2d.AddKeypoint"
8554: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8555: stepName = "profile3.Relations2d.AddKeypoint"
8556: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8557: stepName = "profile3.Relations2d.AddKeypoint"
8558: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8559: stepName = "profile3.Relations2d.AddFix"
8560: profile3.Relations2d.AddFix(line4)
8561: stepName = "profile3.Relations2d.AddFix"
8562: profile3.Relations2d.AddFix(line6)
8563: stepName = "profile3.End"
8564: validation8 = profile3.[End](1)
8565: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
8566: stepName = "profile3.Visible"
8567: profile3.Visible = False
8568: stepName = "helpers.BodyVolume"
8569: volume9 = BodyVolume(doc)
8570: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8571: array145 = TypedArray("Profile", New Object() {profile3})
8572: model = doc.Models.AddFiniteExtrudedProtrusion(1, array145, PlaneSide(plane1, 2, 2), 0.005)
8573: stepName = "helpers.CheckFeature"
8574: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8575: stepName = "model.ExtrudedProtrusions.Item"
8576: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X03a"
8578: stepName = "helpers.BasePlane"
8579: plane1 = BasePlane(doc, "XY")
8580: stepName = "doc.ProfileSets.Add"
8581: ps2 = doc.ProfileSets.Add()
8582: stepName = "ps2.Profiles.Add"
8583: profile3 = ps2.Profiles.Add(plane1)
8584: stepName = "profile3.Lines2d.AddBy2Points"
8585: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
8586: stepName = "profile3.Lines2d.AddBy2Points"
8587: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
8588: stepName = "profile3.Lines2d.AddBy2Points"
8589: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
8590: stepName = "profile3.Lines2d.AddBy2Points"
8591: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
8592: stepName = "profile3.Relations2d.AddKeypoint"
8593: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8594: stepName = "profile3.Relations2d.AddKeypoint"
8595: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8596: stepName = "profile3.Relations2d.AddKeypoint"
8597: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8598: stepName = "profile3.Relations2d.AddKeypoint"
8599: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8600: stepName = "profile3.Relations2d.AddFix"
8601: profile3.Relations2d.AddFix(line4)
8602: stepName = "profile3.Relations2d.AddFix"
8603: profile3.Relations2d.AddFix(line6)
8604: stepName = "profile3.End"
8605: validation8 = profile3.[End](1)
8606: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
8607: stepName = "profile3.Visible"
8608: profile3.Visible = False
8609: stepName = "helpers.BodyVolume"
8610: volume9 = BodyVolume(doc)
8611: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8612: array146 = TypedArray("Profile", New Object() {profile3})
8613: model = doc.Models.AddFiniteExtrudedProtrusion(1, array146, PlaneSide(plane1, 2, 2), 0.005)
8614: stepName = "helpers.CheckFeature"
8615: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8616: stepName = "model.ExtrudedProtrusions.Item"
8617: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X03b"
8619: stepName = "helpers.BasePlane"
8620: plane1 = BasePlane(doc, "XY")
8621: stepName = "doc.ProfileSets.Add"
8622: ps2 = doc.ProfileSets.Add()
8623: stepName = "ps2.Profiles.Add"
8624: profile3 = ps2.Profiles.Add(plane1)
8625: stepName = "profile3.Lines2d.AddBy2Points"
8626: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
8627: stepName = "profile3.Lines2d.AddBy2Points"
8628: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
8629: stepName = "profile3.Lines2d.AddBy2Points"
8630: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
8631: stepName = "profile3.Lines2d.AddBy2Points"
8632: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
8633: stepName = "profile3.Relations2d.AddKeypoint"
8634: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8635: stepName = "profile3.Relations2d.AddKeypoint"
8636: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8637: stepName = "profile3.Relations2d.AddKeypoint"
8638: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8639: stepName = "profile3.Relations2d.AddKeypoint"
8640: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8641: stepName = "profile3.Relations2d.AddFix"
8642: profile3.Relations2d.AddFix(line4)
8643: stepName = "profile3.Relations2d.AddFix"
8644: profile3.Relations2d.AddFix(line6)
8645: stepName = "profile3.End"
8646: validation8 = profile3.[End](1)
8647: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
8648: stepName = "profile3.Visible"
8649: profile3.Visible = False
8650: stepName = "helpers.BodyVolume"
8651: volume9 = BodyVolume(doc)
8652: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8653: array147 = TypedArray("Profile", New Object() {profile3})
8654: model = doc.Models.AddFiniteExtrudedProtrusion(1, array147, PlaneSide(plane1, 2, 2), 0.005)
8655: stepName = "helpers.CheckFeature"
8656: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8657: stepName = "model.ExtrudedProtrusions.Item"
8658: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X03c"
8660: stepName = "helpers.BasePlane"
8661: plane1 = BasePlane(doc, "XY")
8662: stepName = "doc.ProfileSets.Add"
8663: ps2 = doc.ProfileSets.Add()
8664: stepName = "ps2.Profiles.Add"
8665: profile3 = ps2.Profiles.Add(plane1)
8666: stepName = "profile3.Lines2d.AddBy2Points"
8667: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
8668: stepName = "profile3.Lines2d.AddBy2Points"
8669: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
8670: stepName = "profile3.Lines2d.AddBy2Points"
8671: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
8672: stepName = "profile3.Lines2d.AddBy2Points"
8673: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
8674: stepName = "profile3.Lines2d.AddBy2Points"
8675: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
8676: stepName = "profile3.Lines2d.AddBy2Points"
8677: line9 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.05, 0.03, 0.0, 0), Coordinate(profile3, 0.05, 0.03, 0.0, 1))
8678: stepName = "profile3.Lines2d.AddBy2Points"
8679: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.03, 0.0, 0), Coordinate(profile3, 0.05, 0.03, 0.0, 1), Coordinate(profile3, 0.02, 0.03, 0.0, 0), Coordinate(profile3, 0.02, 0.03, 0.0, 1))
8680: stepName = "profile3.Lines2d.AddBy2Points"
8681: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.03, 0.0, 0), Coordinate(profile3, 0.02, 0.03, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
8682: stepName = "profile3.Relations2d.AddKeypoint"
8683: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8684: stepName = "profile3.Relations2d.AddKeypoint"
8685: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8686: stepName = "profile3.Relations2d.AddKeypoint"
8687: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8688: stepName = "profile3.Relations2d.AddKeypoint"
8689: profile3.Relations2d.AddKeypoint(line7, 1, line8, 0)
8690: stepName = "profile3.Relations2d.AddKeypoint"
8691: profile3.Relations2d.AddKeypoint(line8, 1, line9, 0)
8692: stepName = "profile3.Relations2d.AddKeypoint"
8693: profile3.Relations2d.AddKeypoint(line9, 1, line10, 0)
8694: stepName = "profile3.Relations2d.AddKeypoint"
8695: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
8696: stepName = "profile3.Relations2d.AddKeypoint"
8697: profile3.Relations2d.AddKeypoint(line11, 1, line4, 0)
8698: stepName = "profile3.Relations2d.AddFix"
8699: profile3.Relations2d.AddFix(line4)
8700: stepName = "profile3.Relations2d.AddFix"
8701: profile3.Relations2d.AddFix(line6)
8702: stepName = "profile3.Relations2d.AddFix"
8703: profile3.Relations2d.AddFix(line8)
8704: stepName = "profile3.Relations2d.AddFix"
8705: profile3.Relations2d.AddFix(line10)
8706: stepName = "profile3.End"
8707: validation12 = profile3.[End](1)
8708: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
8709: stepName = "profile3.Visible"
8710: profile3.Visible = False
8711: stepName = "helpers.BodyVolume"
8712: volume13 = BodyVolume(doc)
8713: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8714: array148 = TypedArray("Profile", New Object() {profile3})
8715: model = doc.Models.AddFiniteExtrudedProtrusion(1, array148, PlaneSide(plane1, 2, 2), 0.005)
8716: stepName = "helpers.CheckFeature"
8717: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8718: stepName = "model.ExtrudedProtrusions.Item"
8719: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X04a"
8721: stepName = "helpers.BasePlane"
8722: plane1 = BasePlane(doc, "XY")
8723: stepName = "doc.ProfileSets.Add"
8724: ps2 = doc.ProfileSets.Add()
8725: stepName = "ps2.Profiles.Add"
8726: profile3 = ps2.Profiles.Add(plane1)
8727: stepName = "profile3.Lines2d.AddBy2Points"
8728: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
8729: stepName = "profile3.Lines2d.AddBy2Points"
8730: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
8731: stepName = "profile3.Lines2d.AddBy2Points"
8732: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
8733: stepName = "profile3.Lines2d.AddBy2Points"
8734: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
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
8747: stepName = "profile3.Dimensions.Constraint"
8748: profile3.Dimensions.Constraint = False
8749: stepName = "profile3.Dimensions.AddLength"
8750: dimension8 = profile3.Dimensions.AddLength(line4)
8751: stepName = "profile3.Dimensions.AddLength"
8752: dimension9 = profile3.Dimensions.AddLength(line5)
8753: stepName = "profile3.End"
8754: validation10 = profile3.[End](12)
8755: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
8756: stepName = "profile3.Visible"
8757: profile3.Visible = False
8758: stepName = "helpers.BodyVolume"
8759: volume11 = BodyVolume(doc)
8760: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8761: array149 = TypedArray("Profile", New Object() {profile3})
8762: model = doc.Models.AddFiniteExtrudedProtrusion(1, array149, PlaneSide(plane1, 2, 2), 0.01)
8763: stepName = "helpers.CheckFeature"
8764: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8765: stepName = "model.ExtrudedProtrusions.Item"
8766: feature12 = model.ExtrudedProtrusions.Item(1)
8767: stepName = "helpers.FaceAt"
8768: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
8769: stepName = "doc.RefPlanes.AddParallelByDistance"
8770: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
8771: stepName = "doc.ProfileSets.Add"
8772: ps15 = doc.ProfileSets.Add()
8773: stepName = "ps15.Profiles.Add"
8774: profile16 = ps15.Profiles.Add(plane14)
8775: stepName = "profile16.Lines2d.AddBy2Points"
8776: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.015, 0.01, 0), Coordinate(profile16, -0.005, 0.015, 0.01, 1), Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1))
8777: stepName = "profile16.Dimensions.Constraint"
8778: profile16.Dimensions.Constraint = False
8779: stepName = "profile16.Dimensions.AddLength"
8780: dimension18 = profile16.Dimensions.AddLength(line17)
8781: stepName = "profile16.Lines2d.AddBy2Points"
8782: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1))
8783: stepName = "profile16.Dimensions.Constraint"
8784: profile16.Dimensions.Constraint = False
8785: stepName = "profile16.Dimensions.AddLength"
8786: dimension20 = profile16.Dimensions.AddLength(line19)
8787: stepName = "profile16.Lines2d.AddBy2Points"
8788: line21 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.015, 0.01, 0), Coordinate(profile16, 0.005, 0.015, 0.01, 1))
8789: stepName = "profile16.Dimensions.Constraint"
8790: profile16.Dimensions.Constraint = False
8791: stepName = "profile16.Dimensions.AddLength"
8792: dimension22 = profile16.Dimensions.AddLength(line21)
8793: stepName = "profile16.Relations2d.AddKeypoint"
8794: profile16.Relations2d.AddKeypoint(line17, 1, line19, 0)
8795: stepName = "profile16.Relations2d.AddKeypoint"
8796: profile16.Relations2d.AddKeypoint(line19, 1, line21, 0)
8797: stepName = "profile16.Relations2d.AddFix"
8798: profile16.Relations2d.AddFix(line17)
8799: stepName = "helpers.EdgeAt"
8800: edge23 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
8801: stepName = "profile16.ProjectEdge"
8802: profile16.ProjectEdge(edge23)
8803: stepName = "profile16.End"
8804: validation24 = profile16.[End](1)
8805: stepName = "profile16.Visible"
8806: profile16.Visible = False
8807: stepName = "helpers.BodyVolume"
8808: volume26 = BodyVolume(doc)
8809: stepName = "model.ExtrudedProtrusions.AddFinite"
8810: feature25 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 2, 2), 0.005)
8811: stepName = "helpers.CheckFeature"
8812: CheckFeature(doc, feature25, volume26, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "X04b"
8814: stepName = "helpers.BasePlane"
8815: plane1 = BasePlane(doc, "XY")
8816: stepName = "doc.ProfileSets.Add"
8817: ps2 = doc.ProfileSets.Add()
8818: stepName = "ps2.Profiles.Add"
8819: profile3 = ps2.Profiles.Add(plane1)
8820: stepName = "profile3.Lines2d.AddBy2Points"
8821: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
8822: stepName = "profile3.Lines2d.AddBy2Points"
8823: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
8824: stepName = "profile3.Lines2d.AddBy2Points"
8825: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
8826: stepName = "profile3.Lines2d.AddBy2Points"
8827: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
8828: stepName = "profile3.Relations2d.AddKeypoint"
8829: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8830: stepName = "profile3.Relations2d.AddKeypoint"
8831: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8832: stepName = "profile3.Relations2d.AddKeypoint"
8833: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8834: stepName = "profile3.Relations2d.AddKeypoint"
8835: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8836: stepName = "profile3.Relations2d.AddFix"
8837: profile3.Relations2d.AddFix(line4)
8838: stepName = "profile3.Relations2d.AddFix"
8839: profile3.Relations2d.AddFix(line6)
8840: stepName = "profile3.Dimensions.Constraint"
8841: profile3.Dimensions.Constraint = False
8842: stepName = "profile3.Dimensions.AddLength"
8843: dimension8 = profile3.Dimensions.AddLength(line4)
8844: stepName = "profile3.Dimensions.AddLength"
8845: dimension9 = profile3.Dimensions.AddLength(line5)
8846: stepName = "profile3.End"
8847: validation10 = profile3.[End](12)
8848: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
8849: stepName = "profile3.Visible"
8850: profile3.Visible = False
8851: stepName = "helpers.BodyVolume"
8852: volume11 = BodyVolume(doc)
8853: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8854: array150 = TypedArray("Profile", New Object() {profile3})
8855: model = doc.Models.AddFiniteExtrudedProtrusion(1, array150, PlaneSide(plane1, 2, 2), 0.01)
8856: stepName = "helpers.CheckFeature"
8857: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8858: stepName = "model.ExtrudedProtrusions.Item"
8859: feature12 = model.ExtrudedProtrusions.Item(1)
8860: stepName = "helpers.FaceAt"
8861: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
8862: stepName = "doc.RefPlanes.AddParallelByDistance"
8863: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
8864: stepName = "doc.ProfileSets.Add"
8865: ps15 = doc.ProfileSets.Add()
8866: stepName = "ps15.Profiles.Add"
8867: profile16 = ps15.Profiles.Add(plane14)
8868: stepName = "profile16.Lines2d.AddBy2Points"
8869: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.015, 0.01, 0), Coordinate(profile16, -0.005, 0.015, 0.01, 1), Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1))
8870: stepName = "profile16.Dimensions.Constraint"
8871: profile16.Dimensions.Constraint = False
8872: stepName = "profile16.Dimensions.AddLength"
8873: dimension18 = profile16.Dimensions.AddLength(line17)
8874: stepName = "profile16.Lines2d.AddBy2Points"
8875: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.005, 0.005, 0.01, 0), Coordinate(profile16, -0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1))
8876: stepName = "profile16.Dimensions.Constraint"
8877: profile16.Dimensions.Constraint = False
8878: stepName = "profile16.Dimensions.AddLength"
8879: dimension20 = profile16.Dimensions.AddLength(line19)
8880: stepName = "profile16.Lines2d.AddBy2Points"
8881: line21 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.005, 0.005, 0.01, 0), Coordinate(profile16, 0.005, 0.005, 0.01, 1), Coordinate(profile16, 0.005, 0.015, 0.01, 0), Coordinate(profile16, 0.005, 0.015, 0.01, 1))
8882: stepName = "profile16.Dimensions.Constraint"
8883: profile16.Dimensions.Constraint = False
8884: stepName = "profile16.Dimensions.AddLength"
8885: dimension22 = profile16.Dimensions.AddLength(line21)
8886: stepName = "profile16.Relations2d.AddKeypoint"
8887: profile16.Relations2d.AddKeypoint(line17, 1, line19, 0)
8888: stepName = "profile16.Relations2d.AddKeypoint"
8889: profile16.Relations2d.AddKeypoint(line19, 1, line21, 0)
8890: stepName = "profile16.Relations2d.AddFix"
8891: profile16.Relations2d.AddFix(line17)
8892: stepName = "helpers.EdgeAt"
8893: edge23 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
8894: stepName = "profile16.ProjectEdge"
8895: profile16.ProjectEdge(edge23)
8896: stepName = "profile16.End"
8897: validation24 = profile16.[End](1)
8898: stepName = "profile16.Visible"
8899: profile16.Visible = False
8900: stepName = "helpers.BodyVolume"
8901: volume26 = BodyVolume(doc)
8902: stepName = "model.ExtrudedCutouts.AddFinite"
8903: feature25 = model.ExtrudedCutouts.AddFinite(profile16, 1, PlaneSide(plane14, 2, 1), 0.003)
8904: stepName = "helpers.CheckFeature"
8905: CheckFeature(doc, feature25, volume26, "change", "model.ExtrudedCutouts.AddFinite", False)
            Case "X05a"
8907: stepName = "helpers.BasePlane"
8908: plane1 = BasePlane(doc, "XY")
8909: stepName = "doc.ProfileSets.Add"
8910: ps2 = doc.ProfileSets.Add()
8911: stepName = "ps2.Profiles.Add"
8912: profile3 = ps2.Profiles.Add(plane1)
8913: stepName = "profile3.Lines2d.AddBy2Points"
8914: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
8915: stepName = "profile3.Lines2d.AddBy2Points"
8916: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
8917: stepName = "profile3.Lines2d.AddBy2Points"
8918: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
8919: stepName = "profile3.Lines2d.AddBy2Points"
8920: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
8921: stepName = "profile3.Relations2d.AddKeypoint"
8922: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8923: stepName = "profile3.Relations2d.AddKeypoint"
8924: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8925: stepName = "profile3.Relations2d.AddKeypoint"
8926: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8927: stepName = "profile3.Relations2d.AddKeypoint"
8928: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8929: stepName = "profile3.Relations2d.AddFix"
8930: profile3.Relations2d.AddFix(line4)
8931: stepName = "profile3.Relations2d.AddFix"
8932: profile3.Relations2d.AddFix(line6)
8933: stepName = "profile3.End"
8934: validation8 = profile3.[End](1)
8935: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
8936: stepName = "profile3.Visible"
8937: profile3.Visible = False
8938: stepName = "helpers.BodyVolume"
8939: volume9 = BodyVolume(doc)
8940: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8941: array151 = TypedArray("Profile", New Object() {profile3})
8942: model = doc.Models.AddFiniteExtrudedProtrusion(1, array151, PlaneSide(plane1, 2, 2), 0.005)
8943: stepName = "helpers.CheckFeature"
8944: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8945: stepName = "model.ExtrudedProtrusions.Item"
8946: feature10 = model.ExtrudedProtrusions.Item(1)
8947: stepName = "helpers.BasePlane"
8948: plane11 = BasePlane(doc, "XY")
8949: stepName = "doc.ProfileSets.Add"
8950: ps12 = doc.ProfileSets.Add()
8951: stepName = "ps12.Profiles.Add"
8952: profile13 = ps12.Profiles.Add(plane11)
8953: stepName = "profile13.Lines2d.AddBy2Points"
8954: line14 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1))
8955: stepName = "profile13.Lines2d.AddBy2Points"
8956: line15 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1))
8957: stepName = "profile13.Lines2d.AddBy2Points"
8958: line16 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1))
8959: stepName = "profile13.Lines2d.AddBy2Points"
8960: line17 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1))
8961: stepName = "profile13.Relations2d.AddKeypoint"
8962: profile13.Relations2d.AddKeypoint(line14, 1, line15, 0)
8963: stepName = "profile13.Relations2d.AddKeypoint"
8964: profile13.Relations2d.AddKeypoint(line15, 1, line16, 0)
8965: stepName = "profile13.Relations2d.AddKeypoint"
8966: profile13.Relations2d.AddKeypoint(line16, 1, line17, 0)
8967: stepName = "profile13.Relations2d.AddKeypoint"
8968: profile13.Relations2d.AddKeypoint(line17, 1, line14, 0)
8969: stepName = "profile13.Relations2d.AddFix"
8970: profile13.Relations2d.AddFix(line14)
8971: stepName = "profile13.Relations2d.AddFix"
8972: profile13.Relations2d.AddFix(line16)
8973: stepName = "profile13.End"
8974: validation18 = profile13.[End](1)
8975: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
8976: stepName = "profile13.Visible"
8977: profile13.Visible = False
8978: stepName = "helpers.BodyVolume"
8979: volume20 = BodyVolume(doc)
8980: stepName = "model.ExtrudedProtrusions.AddFinite"
8981: feature19 = model.ExtrudedProtrusions.AddFinite(profile13, 1, PlaneSide(plane11, 2, 2), 0.01)
8982: stepName = "helpers.CheckFeature"
8983: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "X05b"
8985: stepName = "helpers.BasePlane"
8986: plane1 = BasePlane(doc, "XY")
8987: stepName = "doc.ProfileSets.Add"
8988: ps2 = doc.ProfileSets.Add()
8989: stepName = "ps2.Profiles.Add"
8990: profile3 = ps2.Profiles.Add(plane1)
8991: stepName = "profile3.Lines2d.AddBy2Points"
8992: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
8993: stepName = "profile3.Lines2d.AddBy2Points"
8994: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1))
8995: stepName = "profile3.Lines2d.AddBy2Points"
8996: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.02, 0.0, 0), Coordinate(profile3, 0.02, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1))
8997: stepName = "profile3.Lines2d.AddBy2Points"
8998: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.02, 0.0, 0), Coordinate(profile3, 0.0, 0.02, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
8999: stepName = "profile3.Relations2d.AddKeypoint"
9000: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
9001: stepName = "profile3.Relations2d.AddKeypoint"
9002: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
9003: stepName = "profile3.Relations2d.AddKeypoint"
9004: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
9005: stepName = "profile3.Relations2d.AddKeypoint"
9006: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
9007: stepName = "profile3.Relations2d.AddFix"
9008: profile3.Relations2d.AddFix(line4)
9009: stepName = "profile3.Relations2d.AddFix"
9010: profile3.Relations2d.AddFix(line6)
9011: stepName = "profile3.End"
9012: validation8 = profile3.[End](1)
9013: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9014: stepName = "profile3.Visible"
9015: profile3.Visible = False
9016: stepName = "helpers.BodyVolume"
9017: volume9 = BodyVolume(doc)
9018: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9019: array152 = TypedArray("Profile", New Object() {profile3})
9020: model = doc.Models.AddFiniteExtrudedProtrusion(1, array152, PlaneSide(plane1, 2, 2), 0.005)
9021: stepName = "helpers.CheckFeature"
9022: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9023: stepName = "model.ExtrudedProtrusions.Item"
9024: feature10 = model.ExtrudedProtrusions.Item(1)
9025: stepName = "helpers.BasePlane"
9026: plane11 = BasePlane(doc, "XY")
9027: stepName = "doc.ProfileSets.Add"
9028: ps12 = doc.ProfileSets.Add()
9029: stepName = "ps12.Profiles.Add"
9030: profile13 = ps12.Profiles.Add(plane11)
9031: stepName = "profile13.Lines2d.AddBy2Points"
9032: line14 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1))
9033: stepName = "profile13.Lines2d.AddBy2Points"
9034: line15 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.0, 0.0, 0), Coordinate(profile13, 0.05, 0.0, 0.0, 1), Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1))
9035: stepName = "profile13.Lines2d.AddBy2Points"
9036: line16 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.05, 0.02, 0.0, 0), Coordinate(profile13, 0.05, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1))
9037: stepName = "profile13.Lines2d.AddBy2Points"
9038: line17 = profile13.Lines2d.AddBy2Points(Coordinate(profile13, 0.03, 0.02, 0.0, 0), Coordinate(profile13, 0.03, 0.02, 0.0, 1), Coordinate(profile13, 0.03, 0.0, 0.0, 0), Coordinate(profile13, 0.03, 0.0, 0.0, 1))
9039: stepName = "profile13.Relations2d.AddKeypoint"
9040: profile13.Relations2d.AddKeypoint(line14, 1, line15, 0)
9041: stepName = "profile13.Relations2d.AddKeypoint"
9042: profile13.Relations2d.AddKeypoint(line15, 1, line16, 0)
9043: stepName = "profile13.Relations2d.AddKeypoint"
9044: profile13.Relations2d.AddKeypoint(line16, 1, line17, 0)
9045: stepName = "profile13.Relations2d.AddKeypoint"
9046: profile13.Relations2d.AddKeypoint(line17, 1, line14, 0)
9047: stepName = "profile13.Relations2d.AddFix"
9048: profile13.Relations2d.AddFix(line14)
9049: stepName = "profile13.Relations2d.AddFix"
9050: profile13.Relations2d.AddFix(line16)
9051: stepName = "profile13.End"
9052: validation18 = profile13.[End](1)
9053: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
9054: stepName = "profile13.Visible"
9055: profile13.Visible = False
9056: stepName = "helpers.BodyVolume"
9057: volume20 = BodyVolume(doc)
9058: stepName = "model.ExtrudedProtrusions.AddFinite"
9059: feature19 = model.ExtrudedProtrusions.AddFinite(profile13, 1, PlaneSide(plane11, 2, 2), 0.015)
9060: stepName = "helpers.CheckFeature"
9061: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "X06a"
9063: stepName = "helpers.BasePlane"
9064: plane1 = BasePlane(doc, "XY")
9065: stepName = "doc.ProfileSets.Add"
9066: ps2 = doc.ProfileSets.Add()
9067: stepName = "ps2.Profiles.Add"
9068: profile3 = ps2.Profiles.Add(plane1)
9069: stepName = "profile3.Lines2d.AddBy2Points"
9070: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
9071: stepName = "profile3.Dimensions.Constraint"
9072: profile3.Dimensions.Constraint = False
9073: stepName = "profile3.Dimensions.AddLength"
9074: dimension5 = profile3.Dimensions.AddLength(line4)
9075: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
9076: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
9077: stepName = "profile3.Dimensions.Constraint"
9078: profile3.Dimensions.Constraint = False
9079: stepName = "profile3.Dimensions.AddCircularDiameter"
9080: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
9081: stepName = "profile3.Relations2d.AddKeypoint"
9082: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
9083: stepName = "profile3.Relations2d.AddFix"
9084: profile3.Relations2d.AddFix(line4)
9085: stepName = "profile3.End"
9086: validation8 = profile3.[End](12)
9087: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9088: stepName = "profile3.Visible"
9089: profile3.Visible = False
9090: stepName = "helpers.BodyVolume"
9091: volume9 = BodyVolume(doc)
9092: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9093: array153 = TypedArray("Profile", New Object() {profile3})
9094: model = doc.Models.AddFiniteExtrudedProtrusion(1, array153, PlaneSide(plane1, 2, 2), 0.005)
9095: stepName = "helpers.CheckFeature"
9096: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9097: stepName = "model.ExtrudedProtrusions.Item"
9098: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X06b"
9100: stepName = "helpers.BasePlane"
9101: plane1 = BasePlane(doc, "XY")
9102: stepName = "doc.ProfileSets.Add"
9103: ps2 = doc.ProfileSets.Add()
9104: stepName = "ps2.Profiles.Add"
9105: profile3 = ps2.Profiles.Add(plane1)
9106: stepName = "profile3.Lines2d.AddBy2Points"
9107: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
9108: stepName = "profile3.Dimensions.Constraint"
9109: profile3.Dimensions.Constraint = False
9110: stepName = "profile3.Dimensions.AddLength"
9111: dimension5 = profile3.Dimensions.AddLength(line4)
9112: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
9113: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, -0.0, -0.0, 0.0, 0), Coordinate(profile3, -0.0, -0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
9114: stepName = "profile3.Dimensions.Constraint"
9115: profile3.Dimensions.Constraint = False
9116: stepName = "profile3.Dimensions.AddCircularDiameter"
9117: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
9118: stepName = "profile3.Relations2d.AddKeypoint"
9119: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
9120: stepName = "profile3.Relations2d.AddFix"
9121: profile3.Relations2d.AddFix(line4)
9122: stepName = "profile3.End"
9123: validation8 = profile3.[End](12)
9124: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9125: stepName = "profile3.Visible"
9126: profile3.Visible = False
9127: stepName = "helpers.BodyVolume"
9128: volume9 = BodyVolume(doc)
9129: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9130: array154 = TypedArray("Profile", New Object() {profile3})
9131: model = doc.Models.AddFiniteExtrudedProtrusion(1, array154, PlaneSide(plane1, 2, 2), 0.005)
9132: stepName = "helpers.CheckFeature"
9133: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9134: stepName = "model.ExtrudedProtrusions.Item"
9135: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X06c"
9137: stepName = "helpers.BasePlane"
9138: plane1 = BasePlane(doc, "XY")
9139: stepName = "doc.ProfileSets.Add"
9140: ps2 = doc.ProfileSets.Add()
9141: stepName = "ps2.Profiles.Add"
9142: profile3 = ps2.Profiles.Add(plane1)
9143: stepName = "profile3.Lines2d.AddBy2Points"
9144: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.005, 0.0, 0), Coordinate(profile3, -0.01, -0.005, 0.0, 1), Coordinate(profile3, 0.01, -0.005, 0.0, 0), Coordinate(profile3, 0.01, -0.005, 0.0, 1))
9145: stepName = "profile3.Dimensions.Constraint"
9146: profile3.Dimensions.Constraint = False
9147: stepName = "profile3.Dimensions.AddLength"
9148: dimension5 = profile3.Dimensions.AddLength(line4)
9149: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
9150: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, -0.005, 0.0, 0), Coordinate(profile3, 0.01, -0.005, 0.0, 1), Coordinate(profile3, 0.01, 0.005, 0.0, 0), Coordinate(profile3, 0.01, 0.005, 0.0, 1))
9151: stepName = "profile3.Dimensions.Constraint"
9152: profile3.Dimensions.Constraint = False
9153: stepName = "profile3.Dimensions.AddCircularDiameter"
9154: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
9155: stepName = "profile3.Lines2d.AddBy2Points"
9156: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.005, 0.0, 0), Coordinate(profile3, 0.01, 0.005, 0.0, 1), Coordinate(profile3, -0.01, 0.005, 0.0, 0), Coordinate(profile3, -0.01, 0.005, 0.0, 1))
9157: stepName = "profile3.Dimensions.Constraint"
9158: profile3.Dimensions.Constraint = False
9159: stepName = "profile3.Dimensions.AddLength"
9160: dimension9 = profile3.Dimensions.AddLength(line8)
9161: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
9162: arc10 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.005, 0.0, 0), Coordinate(profile3, -0.01, 0.005, 0.0, 1), Coordinate(profile3, -0.01, -0.005, 0.0, 0), Coordinate(profile3, -0.01, -0.005, 0.0, 1))
9163: stepName = "profile3.Dimensions.Constraint"
9164: profile3.Dimensions.Constraint = False
9165: stepName = "profile3.Dimensions.AddCircularDiameter"
9166: dimension11 = profile3.Dimensions.AddCircularDiameter(arc10)
9167: stepName = "profile3.Relations2d.AddKeypoint"
9168: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
9169: stepName = "profile3.Relations2d.AddKeypoint"
9170: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
9171: stepName = "profile3.Relations2d.AddKeypoint"
9172: profile3.Relations2d.AddKeypoint(line8, 1, arc10, 1)
9173: stepName = "profile3.Relations2d.AddFix"
9174: profile3.Relations2d.AddFix(line4)
9175: stepName = "profile3.End"
9176: validation12 = profile3.[End](12)
9177: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
9178: stepName = "profile3.Visible"
9179: profile3.Visible = False
9180: stepName = "helpers.BodyVolume"
9181: volume13 = BodyVolume(doc)
9182: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9183: array155 = TypedArray("Profile", New Object() {profile3})
9184: model = doc.Models.AddFiniteExtrudedProtrusion(1, array155, PlaneSide(plane1, 2, 2), 0.005)
9185: stepName = "helpers.CheckFeature"
9186: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9187: stepName = "model.ExtrudedProtrusions.Item"
9188: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X07a"
9190: stepName = "helpers.BasePlane"
9191: plane1 = BasePlane(doc, "XY")
9192: stepName = "doc.ProfileSets.Add"
9193: ps2 = doc.ProfileSets.Add()
9194: stepName = "ps2.Profiles.Add"
9195: profile3 = ps2.Profiles.Add(plane1)
9196: stepName = "profile3.Lines2d.AddBy2Points"
9197: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
9198: stepName = "profile3.Lines2d.AddBy2Points"
9199: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
9200: stepName = "profile3.Lines2d.AddBy2Points"
9201: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
9202: stepName = "profile3.Lines2d.AddBy2Points"
9203: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
9204: stepName = "profile3.Relations2d.AddKeypoint"
9205: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
9206: stepName = "profile3.Relations2d.AddKeypoint"
9207: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
9208: stepName = "profile3.Relations2d.AddKeypoint"
9209: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
9210: stepName = "profile3.Relations2d.AddKeypoint"
9211: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
9212: stepName = "profile3.Relations2d.AddFix"
9213: profile3.Relations2d.AddFix(line4)
9214: stepName = "profile3.Relations2d.AddFix"
9215: profile3.Relations2d.AddFix(line6)
9216: stepName = "profile3.Dimensions.Constraint"
9217: profile3.Dimensions.Constraint = False
9218: stepName = "profile3.Dimensions.AddLength"
9219: dimension8 = profile3.Dimensions.AddLength(line4)
9220: stepName = "profile3.Dimensions.AddLength"
9221: dimension9 = profile3.Dimensions.AddLength(line5)
9222: stepName = "profile3.Lines2d.AddBy2Points"
9223: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
9224: stepName = "profile3.ToggleConstruction"
9225: profile3.ToggleConstruction(line10)
9226: stepName = "profile3.Relations2d.AddFix"
9227: profile3.Relations2d.AddFix(line10)
9228: stepName = "profile3.Lines2d.AddBy2Points"
9229: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
9230: stepName = "profile3.ToggleConstruction"
9231: profile3.ToggleConstruction(line11)
9232: stepName = "profile3.Relations2d.AddFix"
9233: profile3.Relations2d.AddFix(line11)
9234: stepName = "profile3.End"
9235: validation12 = profile3.[End](1)
9236: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
9237: stepName = "profile3.Visible"
9238: profile3.Visible = False
9239: stepName = "helpers.BodyVolume"
9240: volume13 = BodyVolume(doc)
9241: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9242: array156 = TypedArray("Profile", New Object() {profile3})
9243: model = doc.Models.AddFiniteExtrudedProtrusion(1, array156, PlaneSide(plane1, 2, 2), 0.01)
9244: stepName = "helpers.CheckFeature"
9245: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9246: stepName = "model.ExtrudedProtrusions.Item"
9247: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X07b"
9249: stepName = "helpers.BasePlane"
9250: plane1 = BasePlane(doc, "XY")
9251: stepName = "doc.ProfileSets.Add"
9252: ps2 = doc.ProfileSets.Add()
9253: stepName = "ps2.Profiles.Add"
9254: profile3 = ps2.Profiles.Add(plane1)
9255: stepName = "profile3.Lines2d.AddBy2Points"
9256: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
9257: stepName = "profile3.Lines2d.AddBy2Points"
9258: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
9259: stepName = "profile3.Lines2d.AddBy2Points"
9260: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
9261: stepName = "profile3.Lines2d.AddBy2Points"
9262: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
9263: stepName = "profile3.Relations2d.AddKeypoint"
9264: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
9265: stepName = "profile3.Relations2d.AddKeypoint"
9266: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
9267: stepName = "profile3.Relations2d.AddKeypoint"
9268: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
9269: stepName = "profile3.Relations2d.AddKeypoint"
9270: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
9271: stepName = "profile3.Relations2d.AddFix"
9272: profile3.Relations2d.AddFix(line4)
9273: stepName = "profile3.Relations2d.AddFix"
9274: profile3.Relations2d.AddFix(line6)
9275: stepName = "profile3.End"
9276: validation8 = profile3.[End](1)
9277: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9278: stepName = "profile3.Visible"
9279: profile3.Visible = False
9280: stepName = "helpers.BodyVolume"
9281: volume9 = BodyVolume(doc)
9282: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9283: array157 = TypedArray("Profile", New Object() {profile3})
9284: model = doc.Models.AddFiniteExtrudedProtrusion(1, array157, PlaneSide(plane1, 2, 2), 0.01)
9285: stepName = "helpers.CheckFeature"
9286: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9287: stepName = "model.ExtrudedProtrusions.Item"
9288: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X08a"
9290: stepName = "helpers.BasePlane"
9291: plane1 = BasePlane(doc, "XY")
9292: stepName = "doc.ProfileSets.Add"
9293: ps2 = doc.ProfileSets.Add()
9294: stepName = "ps2.Profiles.Add"
9295: profile3 = ps2.Profiles.Add(plane1)
9296: stepName = "profile3.Lines2d.AddBy2Points"
9297: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
9298: stepName = "profile3.Dimensions.Constraint"
9299: profile3.Dimensions.Constraint = False
9300: stepName = "profile3.Dimensions.AddLength"
9301: dimension5 = profile3.Dimensions.AddLength(line4)
9302: stepName = "profile3.Lines2d.AddBy2Points"
9303: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.012, 0.0, 0), Coordinate(profile3, 0.01, 0.012, 0.0, 1))
9304: stepName = "profile3.Dimensions.Constraint"
9305: profile3.Dimensions.Constraint = False
9306: stepName = "profile3.Dimensions.AddLength"
9307: dimension7 = profile3.Dimensions.AddLength(line6)
9308: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
9309: arc8 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.007, 0.012, 0.0, 0), Coordinate(profile3, 0.007, 0.012, 0.0, 1), Coordinate(profile3, 0.01, 0.012, 0.0, 0), Coordinate(profile3, 0.01, 0.012, 0.0, 1), Coordinate(profile3, 0.007, 0.015, 0.0, 0), Coordinate(profile3, 0.007, 0.015, 0.0, 1))
9310: stepName = "profile3.Dimensions.Constraint"
9311: profile3.Dimensions.Constraint = False
9312: stepName = "profile3.Dimensions.AddCircularDiameter"
9313: dimension9 = profile3.Dimensions.AddCircularDiameter(arc8)
9314: stepName = "profile3.Lines2d.AddBy2Points"
9315: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.007, 0.015, 0.0, 0), Coordinate(profile3, 0.007, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
9316: stepName = "profile3.Dimensions.Constraint"
9317: profile3.Dimensions.Constraint = False
9318: stepName = "profile3.Dimensions.AddLength"
9319: dimension11 = profile3.Dimensions.AddLength(line10)
9320: stepName = "profile3.Lines2d.AddBy2Points"
9321: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
9322: stepName = "profile3.Dimensions.Constraint"
9323: profile3.Dimensions.Constraint = False
9324: stepName = "profile3.Dimensions.AddLength"
9325: dimension13 = profile3.Dimensions.AddLength(line12)
9326: stepName = "profile3.Relations2d.AddKeypoint"
9327: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
9328: stepName = "profile3.Relations2d.AddKeypoint"
9329: profile3.Relations2d.AddKeypoint(line6, 1, arc8, 1)
9330: stepName = "profile3.Relations2d.AddKeypoint"
9331: profile3.Relations2d.AddKeypoint(arc8, 2, line10, 0)
9332: stepName = "profile3.Relations2d.AddKeypoint"
9333: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
9334: stepName = "profile3.Relations2d.AddFix"
9335: profile3.Relations2d.AddFix(line4)
9336: stepName = "profile3.End"
9337: validation14 = profile3.[End](12)
9338: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
9339: stepName = "profile3.Visible"
9340: profile3.Visible = False
9341: stepName = "helpers.BodyVolume"
9342: volume15 = BodyVolume(doc)
9343: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9344: array158 = TypedArray("Profile", New Object() {profile3})
9345: model = doc.Models.AddFiniteExtrudedProtrusion(1, array158, PlaneSide(plane1, 2, 2), 0.01)
9346: stepName = "helpers.CheckFeature"
9347: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9348: stepName = "model.ExtrudedProtrusions.Item"
9349: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "X08b"
9351: stepName = "helpers.BasePlane"
9352: plane1 = BasePlane(doc, "XY")
9353: stepName = "doc.ProfileSets.Add"
9354: ps2 = doc.ProfileSets.Add()
9355: stepName = "ps2.Profiles.Add"
9356: profile3 = ps2.Profiles.Add(plane1)
9357: stepName = "profile3.Lines2d.AddBy2Points"
9358: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
9359: stepName = "profile3.Dimensions.Constraint"
9360: profile3.Dimensions.Constraint = False
9361: stepName = "profile3.Dimensions.AddLength"
9362: dimension5 = profile3.Dimensions.AddLength(line4)
9363: stepName = "profile3.Lines2d.AddBy2Points"
9364: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
9365: stepName = "profile3.Dimensions.Constraint"
9366: profile3.Dimensions.Constraint = False
9367: stepName = "profile3.Dimensions.AddLength"
9368: dimension7 = profile3.Dimensions.AddLength(line6)
9369: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
9370: arc8 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.005, 0.01, 0.0, 0), Coordinate(profile3, 0.005, 0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, 0.005, 0.015, 0.0, 0), Coordinate(profile3, 0.005, 0.015, 0.0, 1))
9371: stepName = "profile3.Dimensions.Constraint"
9372: profile3.Dimensions.Constraint = False
9373: stepName = "profile3.Dimensions.AddCircularDiameter"
9374: dimension9 = profile3.Dimensions.AddCircularDiameter(arc8)
9375: stepName = "profile3.Lines2d.AddBy2Points"
9376: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.015, 0.0, 0), Coordinate(profile3, 0.005, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
9377: stepName = "profile3.Dimensions.Constraint"
9378: profile3.Dimensions.Constraint = False
9379: stepName = "profile3.Dimensions.AddLength"
9380: dimension11 = profile3.Dimensions.AddLength(line10)
9381: stepName = "profile3.Lines2d.AddBy2Points"
9382: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
9383: stepName = "profile3.Dimensions.Constraint"
9384: profile3.Dimensions.Constraint = False
9385: stepName = "profile3.Dimensions.AddLength"
9386: dimension13 = profile3.Dimensions.AddLength(line12)
9387: stepName = "profile3.Relations2d.AddKeypoint"
9388: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
9389: stepName = "profile3.Relations2d.AddKeypoint"
9390: profile3.Relations2d.AddKeypoint(line6, 1, arc8, 1)
9391: stepName = "profile3.Relations2d.AddKeypoint"
9392: profile3.Relations2d.AddKeypoint(arc8, 2, line10, 0)
9393: stepName = "profile3.Relations2d.AddKeypoint"
9394: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
9395: stepName = "profile3.Relations2d.AddFix"
9396: profile3.Relations2d.AddFix(line4)
9397: stepName = "profile3.End"
9398: validation14 = profile3.[End](12)
9399: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
9400: stepName = "profile3.Visible"
9401: profile3.Visible = False
9402: stepName = "helpers.BodyVolume"
9403: volume15 = BodyVolume(doc)
9404: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9405: array159 = TypedArray("Profile", New Object() {profile3})
9406: model = doc.Models.AddFiniteExtrudedProtrusion(1, array159, PlaneSide(plane1, 2, 2), 0.01)
9407: stepName = "helpers.CheckFeature"
9408: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9409: stepName = "model.ExtrudedProtrusions.Item"
9410: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "X09a"
9412: stepName = "helpers.BasePlane"
9413: plane1 = BasePlane(doc, "XY")
9414: stepName = "doc.ProfileSets.Add"
9415: ps2 = doc.ProfileSets.Add()
9416: stepName = "ps2.Profiles.Add"
9417: profile3 = ps2.Profiles.Add(plane1)
9418: stepName = "profile3.BSplineCurves2d.AddByPointsWithCloseOption"
9419: array160 = TypedArray("Double", New Object() {Coordinate(profile3, -0.02, 0.0, 0.0, 0), Coordinate(profile3, -0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.0, -0.01, 0.0, 0), Coordinate(profile3, 0.0, -0.01, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1)})
9420: spline4 = profile3.BSplineCurves2d.AddByPointsWithCloseOption(4, 4, array160, True)
9421: stepName = "profile3.End"
9422: validation5 = profile3.[End](12)
9423: If CInt(validation5) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation5))
9424: stepName = "profile3.Visible"
9425: profile3.Visible = False
9426: stepName = "helpers.BodyVolume"
9427: volume6 = BodyVolume(doc)
9428: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9429: array161 = TypedArray("Profile", New Object() {profile3})
9430: model = doc.Models.AddFiniteExtrudedProtrusion(1, array161, PlaneSide(plane1, 2, 2), 0.005)
9431: stepName = "helpers.CheckFeature"
9432: CheckFeature(doc, model, volume6, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9433: stepName = "model.ExtrudedProtrusions.Item"
9434: feature7 = model.ExtrudedProtrusions.Item(1)
            Case "X10a"
9436: stepName = "helpers.BasePlane"
9437: plane1 = BasePlane(doc, "XY")
9438: stepName = "doc.ProfileSets.Add"
9439: ps2 = doc.ProfileSets.Add()
9440: stepName = "ps2.Profiles.Add"
9441: profile3 = ps2.Profiles.Add(plane1)
9442: stepName = "profile3.Circles2d.AddByCenterRadius"
9443: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
9444: stepName = "profile3.Relations2d.AddFix"
9445: profile3.Relations2d.AddFix(circle4)
9446: stepName = "profile3.Dimensions.Constraint"
9447: profile3.Dimensions.Constraint = False
9448: stepName = "profile3.Dimensions.AddCircularDiameter"
9449: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
9450: stepName = "profile3.Lines2d.AddBy2Points"
9451: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
9452: stepName = "profile3.SetAxisOfRevolution"
9453: axis7 = profile3.SetAxisOfRevolution(axisline6)
9454: stepName = "profile3.End"
9455: validation8 = profile3.[End](12)
9456: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9457: stepName = "profile3.Visible"
9458: profile3.Visible = False
9459: stepName = "helpers.BodyVolume"
9460: volume9 = BodyVolume(doc)
9461: stepName = "doc.Models.AddFiniteBaseHelix"
9462: array162 = TypedArray("Profile", New Object() {profile3})
9463: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array162, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
9464: stepName = "helpers.CheckFeature"
9465: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10b"
9467: stepName = "helpers.BasePlane"
9468: plane1 = BasePlane(doc, "XY")
9469: stepName = "doc.ProfileSets.Add"
9470: ps2 = doc.ProfileSets.Add()
9471: stepName = "ps2.Profiles.Add"
9472: profile3 = ps2.Profiles.Add(plane1)
9473: stepName = "profile3.Circles2d.AddByCenterRadius"
9474: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
9475: stepName = "profile3.Relations2d.AddFix"
9476: profile3.Relations2d.AddFix(circle4)
9477: stepName = "profile3.Dimensions.Constraint"
9478: profile3.Dimensions.Constraint = False
9479: stepName = "profile3.Dimensions.AddCircularDiameter"
9480: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
9481: stepName = "profile3.Lines2d.AddBy2Points"
9482: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
9483: stepName = "profile3.SetAxisOfRevolution"
9484: axis7 = profile3.SetAxisOfRevolution(axisline6)
9485: stepName = "profile3.End"
9486: validation8 = profile3.[End](12)
9487: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9488: stepName = "profile3.Visible"
9489: profile3.Visible = False
9490: stepName = "helpers.BodyVolume"
9491: volume9 = BodyVolume(doc)
9492: stepName = "doc.Models.AddFiniteBaseHelix"
9493: array163 = TypedArray("Profile", New Object() {profile3})
9494: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igEnd"), 1, array163, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
9495: stepName = "helpers.CheckFeature"
9496: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10c"
9498: stepName = "helpers.BasePlane"
9499: plane1 = BasePlane(doc, "XY")
9500: stepName = "doc.ProfileSets.Add"
9501: ps2 = doc.ProfileSets.Add()
9502: stepName = "ps2.Profiles.Add"
9503: profile3 = ps2.Profiles.Add(plane1)
9504: stepName = "profile3.Circles2d.AddByCenterRadius"
9505: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
9506: stepName = "profile3.Relations2d.AddFix"
9507: profile3.Relations2d.AddFix(circle4)
9508: stepName = "profile3.Dimensions.Constraint"
9509: profile3.Dimensions.Constraint = False
9510: stepName = "profile3.Dimensions.AddCircularDiameter"
9511: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
9512: stepName = "profile3.Lines2d.AddBy2Points"
9513: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
9514: stepName = "profile3.SetAxisOfRevolution"
9515: axis7 = profile3.SetAxisOfRevolution(axisline6)
9516: stepName = "profile3.End"
9517: validation8 = profile3.[End](12)
9518: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9519: stepName = "profile3.Visible"
9520: profile3.Visible = False
9521: stepName = "helpers.BodyVolume"
9522: volume9 = BodyVolume(doc)
9523: stepName = "doc.Models.AddFiniteBaseHelix"
9524: array164 = TypedArray("Profile", New Object() {profile3})
9525: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array164, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igLeft"))
9526: stepName = "helpers.CheckFeature"
9527: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10d"
9529: stepName = "helpers.BasePlane"
9530: plane1 = BasePlane(doc, "XY")
9531: stepName = "doc.ProfileSets.Add"
9532: ps2 = doc.ProfileSets.Add()
9533: stepName = "ps2.Profiles.Add"
9534: profile3 = ps2.Profiles.Add(plane1)
9535: stepName = "profile3.Circles2d.AddByCenterRadius"
9536: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
9537: stepName = "profile3.Relations2d.AddFix"
9538: profile3.Relations2d.AddFix(circle4)
9539: stepName = "profile3.Dimensions.Constraint"
9540: profile3.Dimensions.Constraint = False
9541: stepName = "profile3.Dimensions.AddCircularDiameter"
9542: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
9543: stepName = "profile3.Lines2d.AddBy2Points"
9544: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
9545: stepName = "profile3.SetAxisOfRevolution"
9546: axis7 = profile3.SetAxisOfRevolution(axisline6)
9547: stepName = "profile3.End"
9548: validation8 = profile3.[End](12)
9549: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9550: stepName = "profile3.Visible"
9551: profile3.Visible = False
9552: stepName = "helpers.BodyVolume"
9553: volume9 = BodyVolume(doc)
9554: stepName = "doc.Models.AddFiniteBaseHelix"
9555: array165 = TypedArray("Profile", New Object() {profile3})
9556: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array165, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
9557: stepName = "helpers.CheckFeature"
9558: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10e"
9560: stepName = "helpers.BasePlane"
9561: plane1 = BasePlane(doc, "XY")
9562: stepName = "doc.ProfileSets.Add"
9563: ps2 = doc.ProfileSets.Add()
9564: stepName = "ps2.Profiles.Add"
9565: profile3 = ps2.Profiles.Add(plane1)
9566: stepName = "profile3.Circles2d.AddByCenterRadius"
9567: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), 0.001)
9568: stepName = "profile3.Relations2d.AddFix"
9569: profile3.Relations2d.AddFix(circle4)
9570: stepName = "profile3.Dimensions.Constraint"
9571: profile3.Dimensions.Constraint = False
9572: stepName = "profile3.Dimensions.AddCircularDiameter"
9573: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
9574: stepName = "profile3.Lines2d.AddBy2Points"
9575: axisline6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.1, 0.0, 0), Coordinate(profile3, 0.0, 0.1, 0.0, 1))
9576: stepName = "profile3.SetAxisOfRevolution"
9577: axis7 = profile3.SetAxisOfRevolution(axisline6)
9578: stepName = "profile3.End"
9579: validation8 = profile3.[End](12)
9580: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9581: stepName = "profile3.Visible"
9582: profile3.Visible = False
9583: stepName = "helpers.BodyVolume"
9584: volume9 = BodyVolume(doc)
9585: stepName = "doc.Models.AddFiniteBaseHelix"
9586: array166 = TypedArray("Profile", New Object() {profile3})
9587: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array166, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4.0, ApiConstant("FeaturePropertyConstants", "igRight"))
9588: stepName = "helpers.CheckFeature"
9589: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X10g"
9591: stepName = "helpers.BasePlane"
9592: plane1 = BasePlane(doc, "XY")
9593: stepName = "doc.ProfileSets.Add"
9594: ps2 = doc.ProfileSets.Add()
9595: stepName = "ps2.Profiles.Add"
9596: profile3 = ps2.Profiles.Add(plane1)
9597: stepName = "profile3.Circles2d.AddByCenterRadius"
9598: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.008, -0.006, 0.0, 0), Coordinate(profile3, 0.008, -0.006, 0.0, 1), 0.001)
9599: stepName = "profile3.Relations2d.AddFix"
9600: profile3.Relations2d.AddFix(circle4)
9601: stepName = "profile3.Dimensions.Constraint"
9602: profile3.Dimensions.Constraint = False
9603: stepName = "profile3.Dimensions.AddCircularDiameter"
9604: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
9605: stepName = "profile3.Lines2d.AddBy2Points"
9606: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.04, 0.0, 0), Coordinate(profile3, 0.03, 0.04, 0.0, 1))
9607: stepName = "profile3.ToggleConstruction"
9608: profile3.ToggleConstruction(line6)
9609: stepName = "profile3.Relations2d.AddFix"
9610: profile3.Relations2d.AddFix(line6)
9611: stepName = "profile3.SetAxisOfRevolution"
9612: axis7 = profile3.SetAxisOfRevolution(line6)
9613: stepName = "profile3.End"
9614: validation8 = profile3.[End](1)
9615: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9616: stepName = "profile3.Visible"
9617: profile3.Visible = False
9618: stepName = "helpers.BodyVolume"
9619: volume9 = BodyVolume(doc)
9620: stepName = "doc.Models.AddFiniteBaseHelix"
9621: array167 = TypedArray("Profile", New Object() {profile3})
9622: model = doc.Models.AddFiniteBaseHelix(axis7, ApiConstant("FeaturePropertyConstants", "igStart"), 1, array167, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.005, 4, ApiConstant("FeaturePropertyConstants", "igRight"))
9623: stepName = "helpers.CheckFeature"
9624: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteBaseHelix", True)
            Case "X11a"
9626: stepName = "helpers.BasePlane"
9627: plane1 = BasePlane(doc, "XY")
9628: stepName = "doc.ProfileSets.Add"
9629: ps2 = doc.ProfileSets.Add()
9630: stepName = "ps2.Profiles.Add"
9631: profile3 = ps2.Profiles.Add(plane1)
9632: stepName = "profile3.Lines2d.AddBy2Points"
9633: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
9634: stepName = "profile3.Dimensions.Constraint"
9635: profile3.Dimensions.Constraint = False
9636: stepName = "profile3.Dimensions.AddLength"
9637: dimension5 = profile3.Dimensions.AddLength(line4)
9638: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
9639: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
9640: stepName = "profile3.Dimensions.Constraint"
9641: profile3.Dimensions.Constraint = False
9642: stepName = "profile3.Dimensions.AddCircularDiameter"
9643: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
9644: stepName = "profile3.Relations2d.AddKeypoint"
9645: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
9646: stepName = "profile3.Relations2d.AddFix"
9647: profile3.Relations2d.AddFix(line4)
9648: stepName = "profile3.End"
9649: validation8 = profile3.[End](12)
9650: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9651: stepName = "profile3.Visible"
9652: profile3.Visible = False
9653: stepName = "helpers.BodyVolume"
9654: volume9 = BodyVolume(doc)
9655: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9656: array168 = TypedArray("Profile", New Object() {profile3})
9657: model = doc.Models.AddFiniteExtrudedProtrusion(1, array168, PlaneSide(plane1, 2, 2), 0.03)
9658: stepName = "helpers.CheckFeature"
9659: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9660: stepName = "model.ExtrudedProtrusions.Item"
9661: feature10 = model.ExtrudedProtrusions.Item(1)
9662: stepName = "helpers.BasePlane"
9663: plane11 = BasePlane(doc, "XZ")
9664: stepName = "doc.RefPlanes.AddParallelByDistance"
9665: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 1, 2))
9666: stepName = "doc.ProfileSets.Add"
9667: ps13 = doc.ProfileSets.Add()
9668: stepName = "ps13.Profiles.Add"
9669: profile14 = ps13.Profiles.Add(plane12)
9670: stepName = "profile14.Lines2d.AddBy2Points"
9671: line15 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1))
9672: stepName = "profile14.Lines2d.AddBy2Points"
9673: line16 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1))
9674: stepName = "profile14.Lines2d.AddBy2Points"
9675: line17 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1))
9676: stepName = "profile14.Lines2d.AddBy2Points"
9677: line18 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1))
9678: stepName = "profile14.Relations2d.AddKeypoint"
9679: profile14.Relations2d.AddKeypoint(line15, 1, line16, 0)
9680: stepName = "profile14.Relations2d.AddKeypoint"
9681: profile14.Relations2d.AddKeypoint(line16, 1, line17, 0)
9682: stepName = "profile14.Relations2d.AddKeypoint"
9683: profile14.Relations2d.AddKeypoint(line17, 1, line18, 0)
9684: stepName = "profile14.Relations2d.AddKeypoint"
9685: profile14.Relations2d.AddKeypoint(line18, 1, line15, 0)
9686: stepName = "profile14.Relations2d.AddFix"
9687: profile14.Relations2d.AddFix(line15)
9688: stepName = "profile14.Relations2d.AddFix"
9689: profile14.Relations2d.AddFix(line17)
9690: stepName = "profile14.Dimensions.Constraint"
9691: profile14.Dimensions.Constraint = False
9692: stepName = "profile14.Dimensions.AddLength"
9693: dimension19 = profile14.Dimensions.AddLength(line15)
9694: stepName = "profile14.Dimensions.AddLength"
9695: dimension20 = profile14.Dimensions.AddLength(line16)
9696: stepName = "profile14.End"
9697: validation21 = profile14.[End](12)
9698: If CInt(validation21) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation21))
9699: stepName = "profile14.Visible"
9700: profile14.Visible = False
9701: stepName = "helpers.FaceAt"
9702: face23 = FaceAt(model, 0.0, 0.01, 0.015, 0, 1, 0)
9703: stepName = "helpers.FromToFace"
9704: feature22 = FromToFace(model, "ExtrudedProtrusions", profile14, plane12, face23, PlaneSide(plane12, 1, 1))
            Case "X11b"
9706: stepName = "helpers.BasePlane"
9707: plane1 = BasePlane(doc, "XY")
9708: stepName = "doc.ProfileSets.Add"
9709: ps2 = doc.ProfileSets.Add()
9710: stepName = "ps2.Profiles.Add"
9711: profile3 = ps2.Profiles.Add(plane1)
9712: stepName = "profile3.Lines2d.AddBy2Points"
9713: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
9714: stepName = "profile3.Dimensions.Constraint"
9715: profile3.Dimensions.Constraint = False
9716: stepName = "profile3.Dimensions.AddLength"
9717: dimension5 = profile3.Dimensions.AddLength(line4)
9718: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
9719: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
9720: stepName = "profile3.Dimensions.Constraint"
9721: profile3.Dimensions.Constraint = False
9722: stepName = "profile3.Dimensions.AddCircularDiameter"
9723: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
9724: stepName = "profile3.Relations2d.AddKeypoint"
9725: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
9726: stepName = "profile3.Relations2d.AddFix"
9727: profile3.Relations2d.AddFix(line4)
9728: stepName = "profile3.End"
9729: validation8 = profile3.[End](12)
9730: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
9731: stepName = "profile3.Visible"
9732: profile3.Visible = False
9733: stepName = "helpers.BodyVolume"
9734: volume9 = BodyVolume(doc)
9735: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9736: array169 = TypedArray("Profile", New Object() {profile3})
9737: model = doc.Models.AddFiniteExtrudedProtrusion(1, array169, PlaneSide(plane1, 2, 2), 0.03)
9738: stepName = "helpers.CheckFeature"
9739: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9740: stepName = "model.ExtrudedProtrusions.Item"
9741: feature10 = model.ExtrudedProtrusions.Item(1)
9742: stepName = "helpers.BasePlane"
9743: plane11 = BasePlane(doc, "XZ")
9744: stepName = "doc.RefPlanes.AddParallelByDistance"
9745: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 1, 2))
9746: stepName = "doc.ProfileSets.Add"
9747: ps13 = doc.ProfileSets.Add()
9748: stepName = "ps13.Profiles.Add"
9749: profile14 = ps13.Profiles.Add(plane12)
9750: stepName = "profile14.Lines2d.AddBy2Points"
9751: line15 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1))
9752: stepName = "profile14.Lines2d.AddBy2Points"
9753: line16 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1))
9754: stepName = "profile14.Lines2d.AddBy2Points"
9755: line17 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1))
9756: stepName = "profile14.Lines2d.AddBy2Points"
9757: line18 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1))
9758: stepName = "profile14.Relations2d.AddKeypoint"
9759: profile14.Relations2d.AddKeypoint(line15, 1, line16, 0)
9760: stepName = "profile14.Relations2d.AddKeypoint"
9761: profile14.Relations2d.AddKeypoint(line16, 1, line17, 0)
9762: stepName = "profile14.Relations2d.AddKeypoint"
9763: profile14.Relations2d.AddKeypoint(line17, 1, line18, 0)
9764: stepName = "profile14.Relations2d.AddKeypoint"
9765: profile14.Relations2d.AddKeypoint(line18, 1, line15, 0)
9766: stepName = "profile14.Relations2d.AddFix"
9767: profile14.Relations2d.AddFix(line15)
9768: stepName = "profile14.Relations2d.AddFix"
9769: profile14.Relations2d.AddFix(line17)
9770: stepName = "profile14.Dimensions.Constraint"
9771: profile14.Dimensions.Constraint = False
9772: stepName = "profile14.Dimensions.AddLength"
9773: dimension19 = profile14.Dimensions.AddLength(line15)
9774: stepName = "profile14.Dimensions.AddLength"
9775: dimension20 = profile14.Dimensions.AddLength(line16)
9776: stepName = "profile14.End"
9777: validation21 = profile14.[End](12)
9778: If CInt(validation21) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation21))
9779: stepName = "profile14.Visible"
9780: profile14.Visible = False
9781: stepName = "helpers.FaceAt"
9782: face23 = FaceAt(model, 0.0, 0.0, 0.015, 0, -1, 0)
9783: stepName = "helpers.FromToFace"
9784: feature22 = FromToFace(model, "ExtrudedProtrusions", profile14, plane12, face23, PlaneSide(plane12, 1, 1))
            Case "X12a"
9786: stepName = "helpers.BasePlane"
9787: plane1 = BasePlane(doc, "XY")
9788: stepName = "doc.ProfileSets.Add"
9789: ps2 = doc.ProfileSets.Add()
9790: stepName = "ps2.Profiles.Add"
9791: profile3 = ps2.Profiles.Add(plane1)
9792: stepName = "profile3.Lines2d.AddBy2Points"
9793: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
9794: stepName = "profile3.Lines2d.AddBy2Points"
9795: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
9796: stepName = "profile3.Lines2d.AddBy2Points"
9797: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
9798: stepName = "profile3.Lines2d.AddBy2Points"
9799: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
9800: stepName = "profile3.Relations2d.AddKeypoint"
9801: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
9802: stepName = "profile3.Relations2d.AddKeypoint"
9803: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
9804: stepName = "profile3.Relations2d.AddKeypoint"
9805: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
9806: stepName = "profile3.Relations2d.AddKeypoint"
9807: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
9808: stepName = "profile3.Relations2d.AddFix"
9809: profile3.Relations2d.AddFix(line4)
9810: stepName = "profile3.Relations2d.AddFix"
9811: profile3.Relations2d.AddFix(line6)
9812: stepName = "profile3.Dimensions.Constraint"
9813: profile3.Dimensions.Constraint = False
9814: stepName = "profile3.Dimensions.AddLength"
9815: dimension8 = profile3.Dimensions.AddLength(line4)
9816: stepName = "profile3.Dimensions.AddLength"
9817: dimension9 = profile3.Dimensions.AddLength(line5)
9818: stepName = "profile3.End"
9819: validation10 = profile3.[End](12)
9820: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
9821: stepName = "profile3.Visible"
9822: profile3.Visible = False
9823: stepName = "helpers.BodyVolume"
9824: volume11 = BodyVolume(doc)
9825: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9826: array170 = TypedArray("Profile", New Object() {profile3})
9827: model = doc.Models.AddFiniteExtrudedProtrusion(1, array170, PlaneSide(plane1, 2, 2), 0.005)
9828: stepName = "helpers.CheckFeature"
9829: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9830: stepName = "model.ExtrudedProtrusions.Item"
9831: feature12 = model.ExtrudedProtrusions.Item(1)
9832: stepName = "helpers.FaceAt"
9833: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
9834: stepName = "doc.RefPlanes.AddParallelByDistance"
9835: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
9836: stepName = "doc.ProfileSets.Add"
9837: ps15 = doc.ProfileSets.Add()
9838: stepName = "ps15.Profiles.Add"
9839: profile16 = ps15.Profiles.Add(plane14)
9840: stepName = "profile16.Holes2d.Add"
9841: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
9842: stepName = "profile16.End"
9843: validation18 = profile16.[End](1)
9844: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
9845: stepName = "profile16.Visible"
9846: profile16.Visible = False
9847: stepName = "doc.HoleDataCollection.Add"
9848: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
9849: stepName = "helpers.BodyVolume"
9850: volume21 = BodyVolume(doc)
9851: stepName = "model.Holes.AddThroughAll"
9852: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
9853: stepName = "helpers.CheckFeature"
9854: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
9855: stepName = "helpers.BasePlane"
9856: plane22 = BasePlane(doc, "XY")
9857: stepName = "helpers.BodyVolume"
9858: volume24 = BodyVolume(doc)
9859: stepName = "model.Patterns.AddByRectangular"
9860: array171 = TypedArray("Hole", New Object() {hole20})
9861: pattern23 = model.Patterns.AddByRectangular(1, array171, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
9862: stepName = "helpers.CheckFeature"
9863: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "X12b"
9865: stepName = "helpers.BasePlane"
9866: plane1 = BasePlane(doc, "XY")
9867: stepName = "doc.ProfileSets.Add"
9868: ps2 = doc.ProfileSets.Add()
9869: stepName = "ps2.Profiles.Add"
9870: profile3 = ps2.Profiles.Add(plane1)
9871: stepName = "profile3.Lines2d.AddBy2Points"
9872: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
9873: stepName = "profile3.Lines2d.AddBy2Points"
9874: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
9875: stepName = "profile3.Lines2d.AddBy2Points"
9876: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
9877: stepName = "profile3.Lines2d.AddBy2Points"
9878: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
9879: stepName = "profile3.Relations2d.AddKeypoint"
9880: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
9881: stepName = "profile3.Relations2d.AddKeypoint"
9882: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
9883: stepName = "profile3.Relations2d.AddKeypoint"
9884: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
9885: stepName = "profile3.Relations2d.AddKeypoint"
9886: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
9887: stepName = "profile3.Relations2d.AddFix"
9888: profile3.Relations2d.AddFix(line4)
9889: stepName = "profile3.Relations2d.AddFix"
9890: profile3.Relations2d.AddFix(line6)
9891: stepName = "profile3.Dimensions.Constraint"
9892: profile3.Dimensions.Constraint = False
9893: stepName = "profile3.Dimensions.AddLength"
9894: dimension8 = profile3.Dimensions.AddLength(line4)
9895: stepName = "profile3.Dimensions.AddLength"
9896: dimension9 = profile3.Dimensions.AddLength(line5)
9897: stepName = "profile3.End"
9898: validation10 = profile3.[End](12)
9899: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
9900: stepName = "profile3.Visible"
9901: profile3.Visible = False
9902: stepName = "helpers.BodyVolume"
9903: volume11 = BodyVolume(doc)
9904: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9905: array172 = TypedArray("Profile", New Object() {profile3})
9906: model = doc.Models.AddFiniteExtrudedProtrusion(1, array172, PlaneSide(plane1, 2, 2), 0.005)
9907: stepName = "helpers.CheckFeature"
9908: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9909: stepName = "model.ExtrudedProtrusions.Item"
9910: feature12 = model.ExtrudedProtrusions.Item(1)
9911: stepName = "helpers.FaceAt"
9912: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
9913: stepName = "doc.RefPlanes.AddParallelByDistance"
9914: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
9915: stepName = "doc.ProfileSets.Add"
9916: ps15 = doc.ProfileSets.Add()
9917: stepName = "ps15.Profiles.Add"
9918: profile16 = ps15.Profiles.Add(plane14)
9919: stepName = "profile16.Holes2d.Add"
9920: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
9921: stepName = "profile16.End"
9922: validation18 = profile16.[End](1)
9923: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
9924: stepName = "profile16.Visible"
9925: profile16.Visible = False
9926: stepName = "doc.HoleDataCollection.Add"
9927: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
9928: stepName = "helpers.BodyVolume"
9929: volume21 = BodyVolume(doc)
9930: stepName = "model.Holes.AddThroughAll"
9931: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
9932: stepName = "helpers.CheckFeature"
9933: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
9934: stepName = "helpers.BasePlane"
9935: plane22 = BasePlane(doc, "XY")
9936: stepName = "helpers.BodyVolume"
9937: volume24 = BodyVolume(doc)
9938: stepName = "model.Patterns.AddByRectangular"
9939: array173 = TypedArray("Hole", New Object() {hole20})
9940: pattern23 = model.Patterns.AddByRectangular(1, array173, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 5)
9941: stepName = "helpers.CheckFeature"
9942: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
9943: stepName = "helpers.CheckHolePattern"
9944: CheckHolePattern(model, 0.004, -0.02, 0.0, 0.0, 0.01)
            Case "X12c"
9946: stepName = "helpers.BasePlane"
9947: plane1 = BasePlane(doc, "XY")
9948: stepName = "doc.ProfileSets.Add"
9949: ps2 = doc.ProfileSets.Add()
9950: stepName = "ps2.Profiles.Add"
9951: profile3 = ps2.Profiles.Add(plane1)
9952: stepName = "profile3.Lines2d.AddBy2Points"
9953: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
9954: stepName = "profile3.Lines2d.AddBy2Points"
9955: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
9956: stepName = "profile3.Lines2d.AddBy2Points"
9957: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
9958: stepName = "profile3.Lines2d.AddBy2Points"
9959: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
9960: stepName = "profile3.Relations2d.AddKeypoint"
9961: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
9962: stepName = "profile3.Relations2d.AddKeypoint"
9963: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
9964: stepName = "profile3.Relations2d.AddKeypoint"
9965: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
9966: stepName = "profile3.Relations2d.AddKeypoint"
9967: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
9968: stepName = "profile3.Relations2d.AddFix"
9969: profile3.Relations2d.AddFix(line4)
9970: stepName = "profile3.Relations2d.AddFix"
9971: profile3.Relations2d.AddFix(line6)
9972: stepName = "profile3.Dimensions.Constraint"
9973: profile3.Dimensions.Constraint = False
9974: stepName = "profile3.Dimensions.AddLength"
9975: dimension8 = profile3.Dimensions.AddLength(line4)
9976: stepName = "profile3.Dimensions.AddLength"
9977: dimension9 = profile3.Dimensions.AddLength(line5)
9978: stepName = "profile3.End"
9979: validation10 = profile3.[End](12)
9980: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
9981: stepName = "profile3.Visible"
9982: profile3.Visible = False
9983: stepName = "helpers.BodyVolume"
9984: volume11 = BodyVolume(doc)
9985: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
9986: array174 = TypedArray("Profile", New Object() {profile3})
9987: model = doc.Models.AddFiniteExtrudedProtrusion(1, array174, PlaneSide(plane1, 2, 2), 0.005)
9988: stepName = "helpers.CheckFeature"
9989: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
9990: stepName = "model.ExtrudedProtrusions.Item"
9991: feature12 = model.ExtrudedProtrusions.Item(1)
9992: stepName = "helpers.FaceAt"
9993: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
9994: stepName = "doc.RefPlanes.AddParallelByDistance"
9995: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
9996: stepName = "doc.ProfileSets.Add"
9997: ps15 = doc.ProfileSets.Add()
9998: stepName = "ps15.Profiles.Add"
9999: profile16 = ps15.Profiles.Add(plane14)
10000: stepName = "profile16.Holes2d.Add"
10001: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
10002: stepName = "profile16.End"
10003: validation18 = profile16.[End](1)
10004: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
10005: stepName = "profile16.Visible"
10006: profile16.Visible = False
10007: stepName = "doc.HoleDataCollection.Add"
10008: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
10009: stepName = "helpers.BodyVolume"
10010: volume21 = BodyVolume(doc)
10011: stepName = "model.Holes.AddThroughAll"
10012: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
10013: stepName = "helpers.CheckFeature"
10014: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
10015: stepName = "helpers.BasePlane"
10016: plane22 = BasePlane(doc, "XY")
10017: stepName = "helpers.BodyVolume"
10018: volume24 = BodyVolume(doc)
10019: stepName = "model.Patterns.AddByRectangular"
10020: array175 = TypedArray("Hole", New Object() {hole20})
10021: pattern23 = model.Patterns.AddByRectangular(1, array175, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 2)
10022: stepName = "helpers.CheckFeature"
10023: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
10024: stepName = "helpers.CheckHolePattern"
10025: CheckHolePattern(model, 0.004, 0.0, 0.02, -0.01, 0.0)
            Case "X13a"
10027: stepName = "helpers.BasePlane"
10028: plane1 = BasePlane(doc, "XZ")
10029: stepName = "doc.ProfileSets.Add"
10030: ps2 = doc.ProfileSets.Add()
10031: stepName = "ps2.Profiles.Add"
10032: profile3 = ps2.Profiles.Add(plane1)
10033: stepName = "profile3.Lines2d.AddBy2Points"
10034: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
10035: stepName = "profile3.Lines2d.AddBy2Points"
10036: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
10037: stepName = "profile3.Lines2d.AddBy2Points"
10038: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
10039: stepName = "profile3.Lines2d.AddBy2Points"
10040: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
10041: stepName = "profile3.Relations2d.AddKeypoint"
10042: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10043: stepName = "profile3.Relations2d.AddKeypoint"
10044: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10045: stepName = "profile3.Relations2d.AddKeypoint"
10046: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10047: stepName = "profile3.Relations2d.AddKeypoint"
10048: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10049: stepName = "profile3.Relations2d.AddFix"
10050: profile3.Relations2d.AddFix(line4)
10051: stepName = "profile3.Relations2d.AddFix"
10052: profile3.Relations2d.AddFix(line6)
10053: stepName = "profile3.Dimensions.Constraint"
10054: profile3.Dimensions.Constraint = False
10055: stepName = "profile3.Dimensions.AddLength"
10056: dimension8 = profile3.Dimensions.AddLength(line4)
10057: stepName = "profile3.Dimensions.AddLength"
10058: dimension9 = profile3.Dimensions.AddLength(line5)
10059: stepName = "profile3.End"
10060: validation10 = profile3.[End](12)
10061: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10062: stepName = "profile3.Visible"
10063: profile3.Visible = False
10064: stepName = "profile3.Lines2d.AddBy2Points"
10065: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
10066: stepName = "profile3.SetAxisOfRevolution"
10067: axis12 = profile3.SetAxisOfRevolution(axisline11)
10068: stepName = "helpers.BodyVolume"
10069: volume13 = BodyVolume(doc)
10070: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
10071: array176 = TypedArray("Profile", New Object() {profile3})
10072: model = doc.Models.AddFiniteRevolvedProtrusion(1, array176, axis12, 2, 4.71238898038469)
10073: stepName = "helpers.CheckFeature"
10074: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
10075: stepName = "model.RevolvedProtrusions.Item"
10076: feature14 = model.RevolvedProtrusions.Item(1)
            Case "X13b"
10078: stepName = "helpers.BasePlane"
10079: plane1 = BasePlane(doc, "XZ")
10080: stepName = "doc.ProfileSets.Add"
10081: ps2 = doc.ProfileSets.Add()
10082: stepName = "ps2.Profiles.Add"
10083: profile3 = ps2.Profiles.Add(plane1)
10084: stepName = "profile3.Lines2d.AddBy2Points"
10085: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
10086: stepName = "profile3.Lines2d.AddBy2Points"
10087: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
10088: stepName = "profile3.Lines2d.AddBy2Points"
10089: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
10090: stepName = "profile3.Lines2d.AddBy2Points"
10091: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
10092: stepName = "profile3.Relations2d.AddKeypoint"
10093: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10094: stepName = "profile3.Relations2d.AddKeypoint"
10095: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10096: stepName = "profile3.Relations2d.AddKeypoint"
10097: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10098: stepName = "profile3.Relations2d.AddKeypoint"
10099: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10100: stepName = "profile3.Relations2d.AddFix"
10101: profile3.Relations2d.AddFix(line4)
10102: stepName = "profile3.Relations2d.AddFix"
10103: profile3.Relations2d.AddFix(line6)
10104: stepName = "profile3.Dimensions.Constraint"
10105: profile3.Dimensions.Constraint = False
10106: stepName = "profile3.Dimensions.AddLength"
10107: dimension8 = profile3.Dimensions.AddLength(line4)
10108: stepName = "profile3.Dimensions.AddLength"
10109: dimension9 = profile3.Dimensions.AddLength(line5)
10110: stepName = "profile3.End"
10111: validation10 = profile3.[End](12)
10112: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10113: stepName = "profile3.Visible"
10114: profile3.Visible = False
10115: stepName = "profile3.Lines2d.AddBy2Points"
10116: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
10117: stepName = "profile3.SetAxisOfRevolution"
10118: axis12 = profile3.SetAxisOfRevolution(axisline11)
10119: stepName = "helpers.BodyVolume"
10120: volume13 = BodyVolume(doc)
10121: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
10122: array177 = TypedArray("Profile", New Object() {profile3})
10123: model = doc.Models.AddFiniteRevolvedProtrusion(1, array177, axis12, 1, 4.71238898038469)
10124: stepName = "helpers.CheckFeature"
10125: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
10126: stepName = "model.RevolvedProtrusions.Item"
10127: feature14 = model.RevolvedProtrusions.Item(1)
            Case "X14a"
10129: stepName = "helpers.BasePlane"
10130: plane1 = BasePlane(doc, "XY")
10131: stepName = "doc.ProfileSets.Add"
10132: ps2 = doc.ProfileSets.Add()
10133: stepName = "ps2.Profiles.Add"
10134: profile3 = ps2.Profiles.Add(plane1)
10135: stepName = "profile3.Lines2d.AddBy2Points"
10136: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
10137: stepName = "profile3.Lines2d.AddBy2Points"
10138: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
10139: stepName = "profile3.Lines2d.AddBy2Points"
10140: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
10141: stepName = "profile3.Lines2d.AddBy2Points"
10142: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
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
10166: stepName = "helpers.BodyVolume"
10167: volume11 = BodyVolume(doc)
10168: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10169: array178 = TypedArray("Profile", New Object() {profile3})
10170: model = doc.Models.AddFiniteExtrudedProtrusion(1, array178, PlaneSide(plane1, 2, 2), 0.01)
10171: stepName = "helpers.CheckFeature"
10172: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10173: stepName = "model.ExtrudedProtrusions.Item"
10174: feature12 = model.ExtrudedProtrusions.Item(1)
10175: stepName = "helpers.FaceAt"
10176: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
10177: stepName = "doc.RefPlanes.AddParallelByDistance"
10178: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
10179: stepName = "doc.ProfileSets.Add"
10180: ps15 = doc.ProfileSets.Add()
10181: stepName = "ps15.Profiles.Add"
10182: profile16 = ps15.Profiles.Add(plane14)
10183: stepName = "profile16.Lines2d.AddBy2Points"
10184: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
10185: stepName = "profile16.Lines2d.AddBy2Points"
10186: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
10187: stepName = "profile16.Lines2d.AddBy2Points"
10188: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
10189: stepName = "profile16.Lines2d.AddBy2Points"
10190: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
10191: stepName = "profile16.Relations2d.AddKeypoint"
10192: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
10193: stepName = "profile16.Relations2d.AddKeypoint"
10194: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
10195: stepName = "profile16.Relations2d.AddKeypoint"
10196: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
10197: stepName = "profile16.Relations2d.AddKeypoint"
10198: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
10199: stepName = "profile16.Relations2d.AddFix"
10200: profile16.Relations2d.AddFix(line17)
10201: stepName = "profile16.Relations2d.AddFix"
10202: profile16.Relations2d.AddFix(line19)
10203: stepName = "profile16.Dimensions.Constraint"
10204: profile16.Dimensions.Constraint = False
10205: stepName = "profile16.Dimensions.AddLength"
10206: dimension21 = profile16.Dimensions.AddLength(line17)
10207: stepName = "profile16.Dimensions.AddLength"
10208: dimension22 = profile16.Dimensions.AddLength(line18)
10209: stepName = "profile16.End"
10210: validation23 = profile16.[End](1)
10211: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
10212: stepName = "profile16.Visible"
10213: profile16.Visible = False
10214: stepName = "helpers.BodyVolume"
10215: volume25 = BodyVolume(doc)
10216: stepName = "model.ExtrudedProtrusions.AddFinite"
10217: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
10218: stepName = "helpers.CheckFeature"
10219: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
10220: stepName = "helpers.EdgeAt"
10221: edge26 = EdgeAt(model, -0.0025, 0.0175, 0.0025, 1)
10222: stepName = "helpers.EdgeAt"
10223: edge27 = EdgeAt(model, -0.0025, 0.0175, 0.0075, 1)
10224: stepName = "helpers.EdgeAt"
10225: edge28 = EdgeAt(model, 0.0025, 0.0175, 0.0025, 1)
10226: stepName = "helpers.EdgeAt"
10227: edge29 = EdgeAt(model, 0.0025, 0.0175, 0.0075, 1)
10228: stepName = "helpers.BodyVolume"
10229: volume31 = BodyVolume(doc)
10230: stepName = "model.Rounds.Add"
10231: array179 = TypedArray("Edge", New Object() {edge26, edge27, edge28, edge29})
10232: array180 = TypedArray("Double", New Object() {0.001, 0.001, 0.001, 0.001})
10233: round30 = model.Rounds.Add(4, array179, array180)
10234: stepName = "helpers.CheckFeature"
10235: CheckFeature(doc, round30, volume31, "change", "model.Rounds.Add", False)
10236: stepName = "helpers.BasePlane"
10237: plane32 = BasePlane(doc, "XZ")
10238: stepName = "helpers.BodyVolume"
10239: volume34 = BodyVolume(doc)
10240: stepName = "model.MirrorCopies.Add"
10241: array181 = TypedArray("Object", New Object() {feature24, round30})
10242: mirror33 = model.MirrorCopies.Add(plane32, 2, array181)
10243: stepName = "helpers.CheckFeature"
10244: CheckFeature(doc, mirror33, volume34, "change", "model.MirrorCopies.Add", False)
            Case "X14b"
10246: stepName = "helpers.BasePlane"
10247: plane1 = BasePlane(doc, "XY")
10248: stepName = "doc.ProfileSets.Add"
10249: ps2 = doc.ProfileSets.Add()
10250: stepName = "ps2.Profiles.Add"
10251: profile3 = ps2.Profiles.Add(plane1)
10252: stepName = "profile3.Lines2d.AddBy2Points"
10253: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
10254: stepName = "profile3.Lines2d.AddBy2Points"
10255: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
10256: stepName = "profile3.Lines2d.AddBy2Points"
10257: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
10258: stepName = "profile3.Lines2d.AddBy2Points"
10259: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
10260: stepName = "profile3.Relations2d.AddKeypoint"
10261: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10262: stepName = "profile3.Relations2d.AddKeypoint"
10263: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10264: stepName = "profile3.Relations2d.AddKeypoint"
10265: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10266: stepName = "profile3.Relations2d.AddKeypoint"
10267: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10268: stepName = "profile3.Relations2d.AddFix"
10269: profile3.Relations2d.AddFix(line4)
10270: stepName = "profile3.Relations2d.AddFix"
10271: profile3.Relations2d.AddFix(line6)
10272: stepName = "profile3.Dimensions.Constraint"
10273: profile3.Dimensions.Constraint = False
10274: stepName = "profile3.Dimensions.AddLength"
10275: dimension8 = profile3.Dimensions.AddLength(line4)
10276: stepName = "profile3.Dimensions.AddLength"
10277: dimension9 = profile3.Dimensions.AddLength(line5)
10278: stepName = "profile3.End"
10279: validation10 = profile3.[End](12)
10280: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10281: stepName = "profile3.Visible"
10282: profile3.Visible = False
10283: stepName = "helpers.BodyVolume"
10284: volume11 = BodyVolume(doc)
10285: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10286: array182 = TypedArray("Profile", New Object() {profile3})
10287: model = doc.Models.AddFiniteExtrudedProtrusion(1, array182, PlaneSide(plane1, 2, 2), 0.01)
10288: stepName = "helpers.CheckFeature"
10289: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10290: stepName = "model.ExtrudedProtrusions.Item"
10291: feature12 = model.ExtrudedProtrusions.Item(1)
10292: stepName = "helpers.FaceAt"
10293: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
10294: stepName = "doc.RefPlanes.AddParallelByDistance"
10295: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
10296: stepName = "doc.ProfileSets.Add"
10297: ps15 = doc.ProfileSets.Add()
10298: stepName = "ps15.Profiles.Add"
10299: profile16 = ps15.Profiles.Add(plane14)
10300: stepName = "profile16.Lines2d.AddBy2Points"
10301: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
10302: stepName = "profile16.Lines2d.AddBy2Points"
10303: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
10304: stepName = "profile16.Lines2d.AddBy2Points"
10305: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
10306: stepName = "profile16.Lines2d.AddBy2Points"
10307: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
10308: stepName = "profile16.Relations2d.AddKeypoint"
10309: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
10310: stepName = "profile16.Relations2d.AddKeypoint"
10311: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
10312: stepName = "profile16.Relations2d.AddKeypoint"
10313: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
10314: stepName = "profile16.Relations2d.AddKeypoint"
10315: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
10316: stepName = "profile16.Relations2d.AddFix"
10317: profile16.Relations2d.AddFix(line17)
10318: stepName = "profile16.Relations2d.AddFix"
10319: profile16.Relations2d.AddFix(line19)
10320: stepName = "profile16.Dimensions.Constraint"
10321: profile16.Dimensions.Constraint = False
10322: stepName = "profile16.Dimensions.AddLength"
10323: dimension21 = profile16.Dimensions.AddLength(line17)
10324: stepName = "profile16.Dimensions.AddLength"
10325: dimension22 = profile16.Dimensions.AddLength(line18)
10326: stepName = "profile16.End"
10327: validation23 = profile16.[End](1)
10328: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
10329: stepName = "profile16.Visible"
10330: profile16.Visible = False
10331: stepName = "helpers.BodyVolume"
10332: volume25 = BodyVolume(doc)
10333: stepName = "model.ExtrudedProtrusions.AddFinite"
10334: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
10335: stepName = "helpers.CheckFeature"
10336: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
10337: stepName = "helpers.EdgeAt"
10338: edge26 = EdgeAt(model, -0.0025, 0.0175, 0.0025, 1)
10339: stepName = "helpers.EdgeAt"
10340: edge27 = EdgeAt(model, -0.0025, 0.0175, 0.0075, 1)
10341: stepName = "helpers.EdgeAt"
10342: edge28 = EdgeAt(model, 0.0025, 0.0175, 0.0025, 1)
10343: stepName = "helpers.EdgeAt"
10344: edge29 = EdgeAt(model, 0.0025, 0.0175, 0.0075, 1)
10345: stepName = "helpers.BodyVolume"
10346: volume31 = BodyVolume(doc)
10347: stepName = "model.Rounds.Add"
10348: array183 = TypedArray("Edge", New Object() {edge26, edge27, edge28, edge29})
10349: array184 = TypedArray("Double", New Object() {0.001, 0.001, 0.001, 0.001})
10350: round30 = model.Rounds.Add(4, array183, array184)
10351: stepName = "helpers.CheckFeature"
10352: CheckFeature(doc, round30, volume31, "change", "model.Rounds.Add", False)
10353: stepName = "helpers.BasePlane"
10354: plane32 = BasePlane(doc, "XZ")
10355: stepName = "helpers.BodyVolume"
10356: volume34 = BodyVolume(doc)
10357: stepName = "model.MirrorCopies.Add"
10358: array185 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
10359: mirror33 = model.MirrorCopies.Add(plane32, 1, array185)
10360: stepName = "helpers.CheckFeature"
10361: CheckFeature(doc, mirror33, volume34, "add", "model.MirrorCopies.Add", False)
            Case "X15a"
10363: stepName = "helpers.BasePlane"
10364: plane1 = BasePlane(doc, "XY")
10365: stepName = "doc.ProfileSets.Add"
10366: ps2 = doc.ProfileSets.Add()
10367: stepName = "ps2.Profiles.Add"
10368: profile3 = ps2.Profiles.Add(plane1)
10369: stepName = "profile3.Lines2d.AddBy2Points"
10370: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
10371: stepName = "profile3.Lines2d.AddBy2Points"
10372: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
10373: stepName = "profile3.Lines2d.AddBy2Points"
10374: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
10375: stepName = "profile3.Lines2d.AddBy2Points"
10376: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
10377: stepName = "profile3.Relations2d.AddKeypoint"
10378: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10379: stepName = "profile3.Relations2d.AddKeypoint"
10380: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10381: stepName = "profile3.Relations2d.AddKeypoint"
10382: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10383: stepName = "profile3.Relations2d.AddKeypoint"
10384: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10385: stepName = "profile3.Relations2d.AddFix"
10386: profile3.Relations2d.AddFix(line4)
10387: stepName = "profile3.Relations2d.AddFix"
10388: profile3.Relations2d.AddFix(line6)
10389: stepName = "profile3.Dimensions.Constraint"
10390: profile3.Dimensions.Constraint = False
10391: stepName = "profile3.Dimensions.AddLength"
10392: dimension8 = profile3.Dimensions.AddLength(line4)
10393: stepName = "profile3.Dimensions.AddLength"
10394: dimension9 = profile3.Dimensions.AddLength(line5)
10395: stepName = "profile3.End"
10396: validation10 = profile3.[End](12)
10397: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10398: stepName = "profile3.Visible"
10399: profile3.Visible = False
10400: stepName = "helpers.BodyVolume"
10401: volume11 = BodyVolume(doc)
10402: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10403: array186 = TypedArray("Profile", New Object() {profile3})
10404: model = doc.Models.AddFiniteExtrudedProtrusion(1, array186, PlaneSide(plane1, 2, 2), 0.01)
10405: stepName = "helpers.CheckFeature"
10406: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10407: stepName = "model.ExtrudedProtrusions.Item"
10408: feature12 = model.ExtrudedProtrusions.Item(1)
10409: stepName = "helpers.EdgeAt"
10410: edge13 = EdgeAt(model, 0.01, 0.0, 0.01, 1)
10411: stepName = "helpers.BodyVolume"
10412: volume15 = BodyVolume(doc)
10413: stepName = "model.Chamfers.AddEqualSetback"
10414: array187 = TypedArray("Edge", New Object() {edge13})
10415: chamfer14 = model.Chamfers.AddEqualSetback(1, array187, 0.001)
10416: stepName = "helpers.CheckFeature"
10417: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
10418: stepName = "helpers.EdgeAt"
10419: edge16 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
10420: stepName = "helpers.BodyVolume"
10421: volume18 = BodyVolume(doc)
10422: stepName = "model.Rounds.Add"
10423: array188 = TypedArray("Edge", New Object() {edge16})
10424: array189 = TypedArray("Double", New Object() {0.002})
10425: round17 = model.Rounds.Add(1, array188, array189)
10426: stepName = "helpers.CheckFeature"
10427: CheckFeature(doc, round17, volume18, "change", "model.Rounds.Add", False)
            Case "X15b"
10429: stepName = "helpers.BasePlane"
10430: plane1 = BasePlane(doc, "XY")
10431: stepName = "doc.ProfileSets.Add"
10432: ps2 = doc.ProfileSets.Add()
10433: stepName = "ps2.Profiles.Add"
10434: profile3 = ps2.Profiles.Add(plane1)
10435: stepName = "profile3.Lines2d.AddBy2Points"
10436: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
10437: stepName = "profile3.Lines2d.AddBy2Points"
10438: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
10439: stepName = "profile3.Lines2d.AddBy2Points"
10440: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
10441: stepName = "profile3.Lines2d.AddBy2Points"
10442: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
10443: stepName = "profile3.Relations2d.AddKeypoint"
10444: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10445: stepName = "profile3.Relations2d.AddKeypoint"
10446: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10447: stepName = "profile3.Relations2d.AddKeypoint"
10448: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10449: stepName = "profile3.Relations2d.AddKeypoint"
10450: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10451: stepName = "profile3.Relations2d.AddFix"
10452: profile3.Relations2d.AddFix(line4)
10453: stepName = "profile3.Relations2d.AddFix"
10454: profile3.Relations2d.AddFix(line6)
10455: stepName = "profile3.Dimensions.Constraint"
10456: profile3.Dimensions.Constraint = False
10457: stepName = "profile3.Dimensions.AddLength"
10458: dimension8 = profile3.Dimensions.AddLength(line4)
10459: stepName = "profile3.Dimensions.AddLength"
10460: dimension9 = profile3.Dimensions.AddLength(line5)
10461: stepName = "profile3.End"
10462: validation10 = profile3.[End](12)
10463: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10464: stepName = "profile3.Visible"
10465: profile3.Visible = False
10466: stepName = "helpers.BodyVolume"
10467: volume11 = BodyVolume(doc)
10468: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10469: array190 = TypedArray("Profile", New Object() {profile3})
10470: model = doc.Models.AddFiniteExtrudedProtrusion(1, array190, PlaneSide(plane1, 2, 2), 0.01)
10471: stepName = "helpers.CheckFeature"
10472: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10473: stepName = "model.ExtrudedProtrusions.Item"
10474: feature12 = model.ExtrudedProtrusions.Item(1)
10475: stepName = "helpers.EdgeAt"
10476: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
10477: stepName = "helpers.BodyVolume"
10478: volume15 = BodyVolume(doc)
10479: stepName = "model.Rounds.Add"
10480: array191 = TypedArray("Edge", New Object() {edge13})
10481: array192 = TypedArray("Double", New Object() {0.002})
10482: round14 = model.Rounds.Add(1, array191, array192)
10483: stepName = "helpers.CheckFeature"
10484: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "E01a"
10486: stepName = "helpers.BasePlane"
10487: plane1 = BasePlane(doc, "XY")
10488: stepName = "doc.RefPlanes.AddParallelByDistance"
10489: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
10490: stepName = "helpers.BasePlane"
10491: plane3 = BasePlane(doc, "XY")
10492: stepName = "doc.RefPlanes.AddParallelByDistance"
10493: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
10494: stepName = "helpers.BasePlane"
10495: plane5 = BasePlane(doc, "XY")
10496: stepName = "doc.ProfileSets.Add"
10497: ps6 = doc.ProfileSets.Add()
10498: stepName = "ps6.Profiles.Add"
10499: profile7 = ps6.Profiles.Add(plane5)
10500: stepName = "profile7.Lines2d.AddBy2Points"
10501: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
10502: stepName = "profile7.Lines2d.AddBy2Points"
10503: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
10504: stepName = "profile7.Lines2d.AddBy2Points"
10505: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
10506: stepName = "profile7.Lines2d.AddBy2Points"
10507: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
10508: stepName = "profile7.Relations2d.AddKeypoint"
10509: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
10510: stepName = "profile7.Relations2d.AddKeypoint"
10511: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
10512: stepName = "profile7.Relations2d.AddKeypoint"
10513: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
10514: stepName = "profile7.Relations2d.AddKeypoint"
10515: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
10516: stepName = "profile7.Relations2d.AddFix"
10517: profile7.Relations2d.AddFix(line8)
10518: stepName = "profile7.Relations2d.AddFix"
10519: profile7.Relations2d.AddFix(line10)
10520: stepName = "profile7.Dimensions.Constraint"
10521: profile7.Dimensions.Constraint = False
10522: stepName = "profile7.Dimensions.AddLength"
10523: dimension12 = profile7.Dimensions.AddLength(line8)
10524: stepName = "profile7.Dimensions.AddLength"
10525: dimension13 = profile7.Dimensions.AddLength(line9)
10526: stepName = "profile7.End"
10527: validation14 = profile7.[End](12)
10528: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
10529: stepName = "profile7.Visible"
10530: profile7.Visible = False
10531: stepName = "helpers.BodyVolume"
10532: volume15 = BodyVolume(doc)
10533: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10534: array193 = TypedArray("Profile", New Object() {profile7})
10535: model = doc.Models.AddFiniteExtrudedProtrusion(1, array193, PlaneSide(plane5, 2, 2), 0.01)
10536: stepName = "helpers.CheckFeature"
10537: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10538: stepName = "model.ExtrudedProtrusions.Item"
10539: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01b"
10541: stepName = "helpers.BasePlane"
10542: plane1 = BasePlane(doc, "XY")
10543: stepName = "doc.RefPlanes.AddParallelByDistance"
10544: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
10545: stepName = "helpers.BasePlane"
10546: plane3 = BasePlane(doc, "XY")
10547: stepName = "doc.RefPlanes.AddParallelByDistance"
10548: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
10549: stepName = "helpers.BasePlane"
10550: plane5 = BasePlane(doc, "XY")
10551: stepName = "doc.ProfileSets.Add"
10552: ps6 = doc.ProfileSets.Add()
10553: stepName = "ps6.Profiles.Add"
10554: profile7 = ps6.Profiles.Add(plane5)
10555: stepName = "profile7.Lines2d.AddBy2Points"
10556: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
10557: stepName = "profile7.Lines2d.AddBy2Points"
10558: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
10559: stepName = "profile7.Lines2d.AddBy2Points"
10560: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
10561: stepName = "profile7.Lines2d.AddBy2Points"
10562: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
10563: stepName = "profile7.Relations2d.AddKeypoint"
10564: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
10565: stepName = "profile7.Relations2d.AddKeypoint"
10566: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
10567: stepName = "profile7.Relations2d.AddKeypoint"
10568: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
10569: stepName = "profile7.Relations2d.AddKeypoint"
10570: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
10571: stepName = "profile7.Relations2d.AddFix"
10572: profile7.Relations2d.AddFix(line8)
10573: stepName = "profile7.Relations2d.AddFix"
10574: profile7.Relations2d.AddFix(line10)
10575: stepName = "profile7.Dimensions.Constraint"
10576: profile7.Dimensions.Constraint = False
10577: stepName = "profile7.Dimensions.AddLength"
10578: dimension12 = profile7.Dimensions.AddLength(line8)
10579: stepName = "profile7.Dimensions.AddLength"
10580: dimension13 = profile7.Dimensions.AddLength(line9)
10581: stepName = "profile7.End"
10582: validation14 = profile7.[End](12)
10583: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
10584: stepName = "profile7.Visible"
10585: profile7.Visible = False
10586: stepName = "helpers.BodyVolume"
10587: volume15 = BodyVolume(doc)
10588: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10589: array194 = TypedArray("Profile", New Object() {profile7})
10590: model = doc.Models.AddFiniteExtrudedProtrusion(1, array194, PlaneSide(plane5, 2, 3), 0.01)
10591: stepName = "helpers.CheckFeature"
10592: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10593: stepName = "model.ExtrudedProtrusions.Item"
10594: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01c"
10596: stepName = "helpers.BasePlane"
10597: plane1 = BasePlane(doc, "XY")
10598: stepName = "doc.RefPlanes.AddParallelByDistance"
10599: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
10600: stepName = "helpers.BasePlane"
10601: plane3 = BasePlane(doc, "XY")
10602: stepName = "doc.RefPlanes.AddParallelByDistance"
10603: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
10604: stepName = "helpers.BasePlane"
10605: plane5 = BasePlane(doc, "XY")
10606: stepName = "doc.ProfileSets.Add"
10607: ps6 = doc.ProfileSets.Add()
10608: stepName = "ps6.Profiles.Add"
10609: profile7 = ps6.Profiles.Add(plane5)
10610: stepName = "profile7.Lines2d.AddBy2Points"
10611: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
10612: stepName = "profile7.Lines2d.AddBy2Points"
10613: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
10614: stepName = "profile7.Lines2d.AddBy2Points"
10615: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
10616: stepName = "profile7.Lines2d.AddBy2Points"
10617: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
10618: stepName = "profile7.Relations2d.AddKeypoint"
10619: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
10620: stepName = "profile7.Relations2d.AddKeypoint"
10621: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
10622: stepName = "profile7.Relations2d.AddKeypoint"
10623: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
10624: stepName = "profile7.Relations2d.AddKeypoint"
10625: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
10626: stepName = "profile7.Relations2d.AddFix"
10627: profile7.Relations2d.AddFix(line8)
10628: stepName = "profile7.Relations2d.AddFix"
10629: profile7.Relations2d.AddFix(line10)
10630: stepName = "profile7.Dimensions.Constraint"
10631: profile7.Dimensions.Constraint = False
10632: stepName = "profile7.Dimensions.AddLength"
10633: dimension12 = profile7.Dimensions.AddLength(line8)
10634: stepName = "profile7.Dimensions.AddLength"
10635: dimension13 = profile7.Dimensions.AddLength(line9)
10636: stepName = "profile7.End"
10637: validation14 = profile7.[End](12)
10638: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
10639: stepName = "profile7.Visible"
10640: profile7.Visible = False
10641: stepName = "helpers.BodyVolume"
10642: volume15 = BodyVolume(doc)
10643: stepName = "helpers.ExtrudeTwoSided"
10644: model = ExtrudeTwoSided(doc, profile7, 0.01, 0.004)
10645: stepName = "helpers.CheckFeature"
10646: CheckFeature(doc, model, volume15, "add", "two-sided extrusion", True)
10647: stepName = "model.ExtrudedProtrusions.Item"
10648: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01d"
10650: stepName = "helpers.BasePlane"
10651: plane1 = BasePlane(doc, "XY")
10652: stepName = "doc.RefPlanes.AddParallelByDistance"
10653: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
10654: stepName = "helpers.BasePlane"
10655: plane3 = BasePlane(doc, "XY")
10656: stepName = "doc.RefPlanes.AddParallelByDistance"
10657: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
10658: stepName = "helpers.BasePlane"
10659: plane5 = BasePlane(doc, "XY")
10660: stepName = "doc.ProfileSets.Add"
10661: ps6 = doc.ProfileSets.Add()
10662: stepName = "ps6.Profiles.Add"
10663: profile7 = ps6.Profiles.Add(plane5)
10664: stepName = "profile7.Lines2d.AddBy2Points"
10665: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
10666: stepName = "profile7.Lines2d.AddBy2Points"
10667: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
10668: stepName = "profile7.Lines2d.AddBy2Points"
10669: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
10670: stepName = "profile7.Lines2d.AddBy2Points"
10671: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
10672: stepName = "profile7.Relations2d.AddKeypoint"
10673: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
10674: stepName = "profile7.Relations2d.AddKeypoint"
10675: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
10676: stepName = "profile7.Relations2d.AddKeypoint"
10677: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
10678: stepName = "profile7.Relations2d.AddKeypoint"
10679: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
10680: stepName = "profile7.Relations2d.AddFix"
10681: profile7.Relations2d.AddFix(line8)
10682: stepName = "profile7.Relations2d.AddFix"
10683: profile7.Relations2d.AddFix(line10)
10684: stepName = "profile7.Dimensions.Constraint"
10685: profile7.Dimensions.Constraint = False
10686: stepName = "profile7.Dimensions.AddLength"
10687: dimension12 = profile7.Dimensions.AddLength(line8)
10688: stepName = "profile7.Dimensions.AddLength"
10689: dimension13 = profile7.Dimensions.AddLength(line9)
10690: stepName = "profile7.End"
10691: validation14 = profile7.[End](12)
10692: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
10693: stepName = "profile7.Visible"
10694: profile7.Visible = False
10695: stepName = "helpers.BasePlane"
10696: plane15 = BasePlane(doc, "XY")
10697: stepName = "doc.RefPlanes.AddParallelByDistance"
10698: plane16 = doc.RefPlanes.AddParallelByDistance(plane15, 0.012, PlaneSide(plane15, 2, 2))
10699: stepName = "helpers.BodyVolume"
10700: volume17 = BodyVolume(doc)
10701: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10702: array195 = TypedArray("Profile", New Object() {profile7})
10703: model = doc.Models.AddFiniteExtrudedProtrusion(1, array195, PlaneSide(plane5, 2, 2), 0.01, System.Reflection.Missing.Value, System.Reflection.Missing.Value, plane5, plane16)
10704: stepName = "helpers.CheckFeature"
10705: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10706: stepName = "model.ExtrudedProtrusions.Item"
10707: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "E01e"
10709: stepName = "helpers.BasePlane"
10710: plane1 = BasePlane(doc, "XY")
10711: stepName = "doc.RefPlanes.AddParallelByDistance"
10712: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
10713: stepName = "helpers.BasePlane"
10714: plane3 = BasePlane(doc, "XY")
10715: stepName = "doc.RefPlanes.AddParallelByDistance"
10716: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
10717: stepName = "helpers.BasePlane"
10718: plane5 = BasePlane(doc, "XY")
10719: stepName = "doc.ProfileSets.Add"
10720: ps6 = doc.ProfileSets.Add()
10721: stepName = "ps6.Profiles.Add"
10722: profile7 = ps6.Profiles.Add(plane5)
10723: stepName = "profile7.Lines2d.AddBy2Points"
10724: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
10725: stepName = "profile7.Lines2d.AddBy2Points"
10726: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
10727: stepName = "profile7.Lines2d.AddBy2Points"
10728: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
10729: stepName = "profile7.Lines2d.AddBy2Points"
10730: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
10731: stepName = "profile7.Relations2d.AddKeypoint"
10732: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
10733: stepName = "profile7.Relations2d.AddKeypoint"
10734: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
10735: stepName = "profile7.Relations2d.AddKeypoint"
10736: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
10737: stepName = "profile7.Relations2d.AddKeypoint"
10738: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
10739: stepName = "profile7.Relations2d.AddFix"
10740: profile7.Relations2d.AddFix(line8)
10741: stepName = "profile7.Relations2d.AddFix"
10742: profile7.Relations2d.AddFix(line10)
10743: stepName = "profile7.Dimensions.Constraint"
10744: profile7.Dimensions.Constraint = False
10745: stepName = "profile7.Dimensions.AddLength"
10746: dimension12 = profile7.Dimensions.AddLength(line8)
10747: stepName = "profile7.Dimensions.AddLength"
10748: dimension13 = profile7.Dimensions.AddLength(line9)
10749: stepName = "profile7.End"
10750: validation14 = profile7.[End](12)
10751: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
10752: stepName = "profile7.Visible"
10753: profile7.Visible = False
10754: stepName = "helpers.BasePlane"
10755: plane15 = BasePlane(doc, "XY")
10756: stepName = "doc.RefPlanes.AddParallelByDistance"
10757: plane16 = doc.RefPlanes.AddParallelByDistance(plane15, 0.012, PlaneSide(plane15, 2, 2))
10758: stepName = "helpers.BasePlane"
10759: plane17 = BasePlane(doc, "XY")
10760: stepName = "doc.RefPlanes.AddParallelByDistance"
10761: plane18 = doc.RefPlanes.AddParallelByDistance(plane17, 0.003, PlaneSide(plane17, 2, 1))
10762: stepName = "helpers.BodyVolume"
10763: volume19 = BodyVolume(doc)
10764: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10765: array196 = TypedArray("Profile", New Object() {profile7})
10766: model = doc.Models.AddFiniteExtrudedProtrusion(1, array196, PlaneSide(plane5, 2, 2), 0.01, System.Reflection.Missing.Value, System.Reflection.Missing.Value, plane18, plane16)
10767: stepName = "helpers.CheckFeature"
10768: CheckFeature(doc, model, volume19, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10769: stepName = "model.ExtrudedProtrusions.Item"
10770: feature20 = model.ExtrudedProtrusions.Item(1)
            Case "E01f"
10772: stepName = "helpers.BasePlane"
10773: plane1 = BasePlane(doc, "XY")
10774: stepName = "doc.RefPlanes.AddParallelByDistance"
10775: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
10776: stepName = "helpers.BasePlane"
10777: plane3 = BasePlane(doc, "XY")
10778: stepName = "doc.RefPlanes.AddParallelByDistance"
10779: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
10780: stepName = "helpers.BasePlane"
10781: plane5 = BasePlane(doc, "XY")
10782: stepName = "doc.ProfileSets.Add"
10783: ps6 = doc.ProfileSets.Add()
10784: stepName = "ps6.Profiles.Add"
10785: profile7 = ps6.Profiles.Add(plane5)
10786: stepName = "profile7.Lines2d.AddBy2Points"
10787: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
10788: stepName = "profile7.Lines2d.AddBy2Points"
10789: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
10790: stepName = "profile7.Lines2d.AddBy2Points"
10791: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
10792: stepName = "profile7.Lines2d.AddBy2Points"
10793: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
10794: stepName = "profile7.Relations2d.AddKeypoint"
10795: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
10796: stepName = "profile7.Relations2d.AddKeypoint"
10797: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
10798: stepName = "profile7.Relations2d.AddKeypoint"
10799: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
10800: stepName = "profile7.Relations2d.AddKeypoint"
10801: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
10802: stepName = "profile7.Relations2d.AddFix"
10803: profile7.Relations2d.AddFix(line8)
10804: stepName = "profile7.Relations2d.AddFix"
10805: profile7.Relations2d.AddFix(line10)
10806: stepName = "profile7.Dimensions.Constraint"
10807: profile7.Dimensions.Constraint = False
10808: stepName = "profile7.Dimensions.AddLength"
10809: dimension12 = profile7.Dimensions.AddLength(line8)
10810: stepName = "profile7.Dimensions.AddLength"
10811: dimension13 = profile7.Dimensions.AddLength(line9)
10812: stepName = "profile7.End"
10813: validation14 = profile7.[End](12)
10814: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
10815: stepName = "profile7.Visible"
10816: profile7.Visible = False
10817: stepName = "helpers.BodyVolume"
10818: volume15 = BodyVolume(doc)
10819: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10820: array197 = TypedArray("Profile", New Object() {profile7})
10821: model = doc.Models.AddFiniteExtrudedProtrusion(1, array197, PlaneSide(plane5, 2, 2), 0.01)
10822: stepName = "helpers.CheckFeature"
10823: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10824: stepName = "model.ExtrudedProtrusions.Item"
10825: feature16 = model.ExtrudedProtrusions.Item(1)
10826: stepName = "helpers.BodyVolume"
10827: volume17 = BodyVolume(doc)
10828: stepName = "helpers.TaperExtrusion"
10829: TaperExtrusion(doc, feature16, 0.08726646259971647, True)
10830: stepName = "helpers.CheckFeature"
10831: CheckFeature(doc, model, volume17, "change", "taper", True)
            Case "E02a"
10833: stepName = "helpers.BasePlane"
10834: plane1 = BasePlane(doc, "XY")
10835: stepName = "doc.ProfileSets.Add"
10836: ps2 = doc.ProfileSets.Add()
10837: stepName = "ps2.Profiles.Add"
10838: profile3 = ps2.Profiles.Add(plane1)
10839: stepName = "profile3.Lines2d.AddBy2Points"
10840: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
10841: stepName = "profile3.Lines2d.AddBy2Points"
10842: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
10843: stepName = "profile3.Lines2d.AddBy2Points"
10844: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
10845: stepName = "profile3.Lines2d.AddBy2Points"
10846: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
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
10870: stepName = "helpers.BodyVolume"
10871: volume11 = BodyVolume(doc)
10872: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10873: array198 = TypedArray("Profile", New Object() {profile3})
10874: model = doc.Models.AddFiniteExtrudedProtrusion(1, array198, PlaneSide(plane1, 2, 2), 0.01)
10875: stepName = "helpers.CheckFeature"
10876: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10877: stepName = "model.ExtrudedProtrusions.Item"
10878: feature12 = model.ExtrudedProtrusions.Item(1)
10879: stepName = "helpers.BasePlane"
10880: plane13 = BasePlane(doc, "XY")
10881: stepName = "doc.ProfileSets.Add"
10882: ps14 = doc.ProfileSets.Add()
10883: stepName = "ps14.Profiles.Add"
10884: profile15 = ps14.Profiles.Add(plane13)
10885: stepName = "profile15.Circles2d.AddByCenterRadius"
10886: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
10887: stepName = "profile15.Relations2d.AddFix"
10888: profile15.Relations2d.AddFix(circle16)
10889: stepName = "profile15.Dimensions.Constraint"
10890: profile15.Dimensions.Constraint = False
10891: stepName = "profile15.Dimensions.AddCircularDiameter"
10892: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
10893: stepName = "profile15.End"
10894: validation18 = profile15.[End](12)
10895: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
10896: stepName = "profile15.Visible"
10897: profile15.Visible = False
10898: stepName = "helpers.NewBody"
10899: NewBody(doc, "Body3")
10900: stepName = "helpers.BodyVolume"
10901: volume19 = BodyVolume(doc)
10902: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10903: array199 = TypedArray("Profile", New Object() {profile15})
10904: model = doc.Models.AddFiniteExtrudedProtrusion(1, array199, PlaneSide(plane13, 2, 2), 0.015)
10905: stepName = "helpers.CheckFeature"
10906: CheckFeature(doc, model, volume19, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
            Case "E02b"
10908: stepName = "helpers.BasePlane"
10909: plane1 = BasePlane(doc, "XY")
10910: stepName = "doc.ProfileSets.Add"
10911: ps2 = doc.ProfileSets.Add()
10912: stepName = "ps2.Profiles.Add"
10913: profile3 = ps2.Profiles.Add(plane1)
10914: stepName = "profile3.Lines2d.AddBy2Points"
10915: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
10916: stepName = "profile3.Lines2d.AddBy2Points"
10917: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
10918: stepName = "profile3.Lines2d.AddBy2Points"
10919: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
10920: stepName = "profile3.Lines2d.AddBy2Points"
10921: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
10922: stepName = "profile3.Relations2d.AddKeypoint"
10923: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10924: stepName = "profile3.Relations2d.AddKeypoint"
10925: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10926: stepName = "profile3.Relations2d.AddKeypoint"
10927: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
10928: stepName = "profile3.Relations2d.AddKeypoint"
10929: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
10930: stepName = "profile3.Relations2d.AddFix"
10931: profile3.Relations2d.AddFix(line4)
10932: stepName = "profile3.Relations2d.AddFix"
10933: profile3.Relations2d.AddFix(line6)
10934: stepName = "profile3.Dimensions.Constraint"
10935: profile3.Dimensions.Constraint = False
10936: stepName = "profile3.Dimensions.AddLength"
10937: dimension8 = profile3.Dimensions.AddLength(line4)
10938: stepName = "profile3.Dimensions.AddLength"
10939: dimension9 = profile3.Dimensions.AddLength(line5)
10940: stepName = "profile3.End"
10941: validation10 = profile3.[End](12)
10942: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
10943: stepName = "profile3.Visible"
10944: profile3.Visible = False
10945: stepName = "helpers.BodyVolume"
10946: volume11 = BodyVolume(doc)
10947: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
10948: array200 = TypedArray("Profile", New Object() {profile3})
10949: model = doc.Models.AddFiniteExtrudedProtrusion(1, array200, PlaneSide(plane1, 2, 2), 0.01)
10950: stepName = "helpers.CheckFeature"
10951: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
10952: stepName = "model.ExtrudedProtrusions.Item"
10953: feature12 = model.ExtrudedProtrusions.Item(1)
10954: stepName = "helpers.BasePlane"
10955: plane13 = BasePlane(doc, "XY")
10956: stepName = "doc.ProfileSets.Add"
10957: ps14 = doc.ProfileSets.Add()
10958: stepName = "ps14.Profiles.Add"
10959: profile15 = ps14.Profiles.Add(plane13)
10960: stepName = "profile15.Circles2d.AddByCenterRadius"
10961: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
10962: stepName = "profile15.Relations2d.AddFix"
10963: profile15.Relations2d.AddFix(circle16)
10964: stepName = "profile15.Dimensions.Constraint"
10965: profile15.Dimensions.Constraint = False
10966: stepName = "profile15.Dimensions.AddCircularDiameter"
10967: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
10968: stepName = "profile15.End"
10969: validation18 = profile15.[End](12)
10970: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
10971: stepName = "profile15.Visible"
10972: profile15.Visible = False
10973: stepName = "helpers.BodyVolume"
10974: volume20 = BodyVolume(doc)
10975: stepName = "model.ExtrudedProtrusions.AddFinite"
10976: feature19 = model.ExtrudedProtrusions.AddFinite(profile15, 1, PlaneSide(plane13, 2, 2), 0.015)
10977: stepName = "helpers.CheckFeature"
10978: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "E02c"
10980: stepName = "helpers.BasePlane"
10981: plane1 = BasePlane(doc, "XY")
10982: stepName = "doc.ProfileSets.Add"
10983: ps2 = doc.ProfileSets.Add()
10984: stepName = "ps2.Profiles.Add"
10985: profile3 = ps2.Profiles.Add(plane1)
10986: stepName = "profile3.Lines2d.AddBy2Points"
10987: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
10988: stepName = "profile3.Lines2d.AddBy2Points"
10989: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
10990: stepName = "profile3.Lines2d.AddBy2Points"
10991: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
10992: stepName = "profile3.Lines2d.AddBy2Points"
10993: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
10994: stepName = "profile3.Relations2d.AddKeypoint"
10995: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
10996: stepName = "profile3.Relations2d.AddKeypoint"
10997: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
10998: stepName = "profile3.Relations2d.AddKeypoint"
10999: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11000: stepName = "profile3.Relations2d.AddKeypoint"
11001: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11002: stepName = "profile3.Relations2d.AddFix"
11003: profile3.Relations2d.AddFix(line4)
11004: stepName = "profile3.Relations2d.AddFix"
11005: profile3.Relations2d.AddFix(line6)
11006: stepName = "profile3.Dimensions.Constraint"
11007: profile3.Dimensions.Constraint = False
11008: stepName = "profile3.Dimensions.AddLength"
11009: dimension8 = profile3.Dimensions.AddLength(line4)
11010: stepName = "profile3.Dimensions.AddLength"
11011: dimension9 = profile3.Dimensions.AddLength(line5)
11012: stepName = "profile3.End"
11013: validation10 = profile3.[End](12)
11014: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11015: stepName = "profile3.Visible"
11016: profile3.Visible = False
11017: stepName = "helpers.BodyVolume"
11018: volume11 = BodyVolume(doc)
11019: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11020: array201 = TypedArray("Profile", New Object() {profile3})
11021: model = doc.Models.AddFiniteExtrudedProtrusion(1, array201, PlaneSide(plane1, 2, 2), 0.01)
11022: stepName = "helpers.CheckFeature"
11023: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11024: stepName = "model.ExtrudedProtrusions.Item"
11025: feature12 = model.ExtrudedProtrusions.Item(1)
11026: stepName = "helpers.BasePlane"
11027: plane13 = BasePlane(doc, "XY")
11028: stepName = "doc.ProfileSets.Add"
11029: ps14 = doc.ProfileSets.Add()
11030: stepName = "ps14.Profiles.Add"
11031: profile15 = ps14.Profiles.Add(plane13)
11032: stepName = "profile15.Circles2d.AddByCenterRadius"
11033: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
11034: stepName = "profile15.Relations2d.AddFix"
11035: profile15.Relations2d.AddFix(circle16)
11036: stepName = "profile15.Dimensions.Constraint"
11037: profile15.Dimensions.Constraint = False
11038: stepName = "profile15.Dimensions.AddCircularDiameter"
11039: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
11040: stepName = "profile15.End"
11041: validation18 = profile15.[End](12)
11042: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
11043: stepName = "profile15.Visible"
11044: profile15.Visible = False
11045: stepName = "helpers.BodyVolume"
11046: volume20 = BodyVolume(doc)
11047: stepName = "model.ExtrudedCutouts.AddFinite"
11048: feature19 = model.ExtrudedCutouts.AddFinite(profile15, 1, PlaneSide(plane13, 2, 2), 0.015)
11049: stepName = "helpers.CheckFeature"
11050: CheckFeature(doc, feature19, volume20, "change", "model.ExtrudedCutouts.AddFinite", False)
            Case "E02d"
11052: stepName = "helpers.BasePlane"
11053: plane1 = BasePlane(doc, "XY")
11054: stepName = "doc.ProfileSets.Add"
11055: ps2 = doc.ProfileSets.Add()
11056: stepName = "ps2.Profiles.Add"
11057: profile3 = ps2.Profiles.Add(plane1)
11058: stepName = "profile3.Lines2d.AddBy2Points"
11059: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11060: stepName = "profile3.Lines2d.AddBy2Points"
11061: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11062: stepName = "profile3.Lines2d.AddBy2Points"
11063: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11064: stepName = "profile3.Lines2d.AddBy2Points"
11065: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11066: stepName = "profile3.Relations2d.AddKeypoint"
11067: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11068: stepName = "profile3.Relations2d.AddKeypoint"
11069: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11070: stepName = "profile3.Relations2d.AddKeypoint"
11071: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11072: stepName = "profile3.Relations2d.AddKeypoint"
11073: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11074: stepName = "profile3.Relations2d.AddFix"
11075: profile3.Relations2d.AddFix(line4)
11076: stepName = "profile3.Relations2d.AddFix"
11077: profile3.Relations2d.AddFix(line6)
11078: stepName = "profile3.Dimensions.Constraint"
11079: profile3.Dimensions.Constraint = False
11080: stepName = "profile3.Dimensions.AddLength"
11081: dimension8 = profile3.Dimensions.AddLength(line4)
11082: stepName = "profile3.Dimensions.AddLength"
11083: dimension9 = profile3.Dimensions.AddLength(line5)
11084: stepName = "profile3.End"
11085: validation10 = profile3.[End](12)
11086: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11087: stepName = "profile3.Visible"
11088: profile3.Visible = False
11089: stepName = "helpers.BodyVolume"
11090: volume11 = BodyVolume(doc)
11091: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11092: array202 = TypedArray("Profile", New Object() {profile3})
11093: model = doc.Models.AddFiniteExtrudedProtrusion(1, array202, PlaneSide(plane1, 2, 2), 0.01)
11094: stepName = "helpers.CheckFeature"
11095: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11096: stepName = "model.ExtrudedProtrusions.Item"
11097: feature12 = model.ExtrudedProtrusions.Item(1)
11098: stepName = "helpers.BasePlane"
11099: plane13 = BasePlane(doc, "XY")
11100: stepName = "doc.ProfileSets.Add"
11101: ps14 = doc.ProfileSets.Add()
11102: stepName = "ps14.Profiles.Add"
11103: profile15 = ps14.Profiles.Add(plane13)
11104: stepName = "profile15.Circles2d.AddByCenterRadius"
11105: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
11106: stepName = "profile15.Relations2d.AddFix"
11107: profile15.Relations2d.AddFix(circle16)
11108: stepName = "profile15.Dimensions.Constraint"
11109: profile15.Dimensions.Constraint = False
11110: stepName = "profile15.Dimensions.AddCircularDiameter"
11111: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
11112: stepName = "profile15.End"
11113: validation18 = profile15.[End](12)
11114: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
11115: stepName = "profile15.Visible"
11116: profile15.Visible = False
11117: stepName = "helpers.NewBody"
11118: NewBody(doc, "Body3")
11119: stepName = "helpers.BodyVolume"
11120: volume19 = BodyVolume(doc)
11121: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11122: array203 = TypedArray("Profile", New Object() {profile15})
11123: model = doc.Models.AddFiniteExtrudedProtrusion(1, array203, PlaneSide(plane13, 2, 2), 0.015)
11124: stepName = "helpers.CheckFeature"
11125: CheckFeature(doc, model, volume19, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11126: stepName = "helpers.BodyVolume"
11127: volume20 = BodyVolume(doc)
11128: stepName = "helpers.IntersectBodies"
11129: IntersectBodies(doc, 1, 2)
11130: stepName = "helpers.CheckFeature"
11131: CheckFeature(doc, model, volume20, "change", "intersect", True)
            Case "E02e"
11133: stepName = "helpers.BasePlane"
11134: plane1 = BasePlane(doc, "XY")
11135: stepName = "doc.ProfileSets.Add"
11136: ps2 = doc.ProfileSets.Add()
11137: stepName = "ps2.Profiles.Add"
11138: profile3 = ps2.Profiles.Add(plane1)
11139: stepName = "profile3.Lines2d.AddBy2Points"
11140: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11141: stepName = "profile3.Lines2d.AddBy2Points"
11142: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11143: stepName = "profile3.Lines2d.AddBy2Points"
11144: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11145: stepName = "profile3.Lines2d.AddBy2Points"
11146: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11147: stepName = "profile3.Relations2d.AddKeypoint"
11148: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11149: stepName = "profile3.Relations2d.AddKeypoint"
11150: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11151: stepName = "profile3.Relations2d.AddKeypoint"
11152: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11153: stepName = "profile3.Relations2d.AddKeypoint"
11154: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11155: stepName = "profile3.Relations2d.AddFix"
11156: profile3.Relations2d.AddFix(line4)
11157: stepName = "profile3.Relations2d.AddFix"
11158: profile3.Relations2d.AddFix(line6)
11159: stepName = "profile3.Dimensions.Constraint"
11160: profile3.Dimensions.Constraint = False
11161: stepName = "profile3.Dimensions.AddLength"
11162: dimension8 = profile3.Dimensions.AddLength(line4)
11163: stepName = "profile3.Dimensions.AddLength"
11164: dimension9 = profile3.Dimensions.AddLength(line5)
11165: stepName = "profile3.End"
11166: validation10 = profile3.[End](12)
11167: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11168: stepName = "profile3.Visible"
11169: profile3.Visible = False
11170: stepName = "helpers.BodyVolume"
11171: volume11 = BodyVolume(doc)
11172: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11173: array204 = TypedArray("Profile", New Object() {profile3})
11174: model = doc.Models.AddFiniteExtrudedProtrusion(1, array204, PlaneSide(plane1, 2, 2), 0.01)
11175: stepName = "helpers.CheckFeature"
11176: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11177: stepName = "model.ExtrudedProtrusions.Item"
11178: feature12 = model.ExtrudedProtrusions.Item(1)
11179: stepName = "helpers.BasePlane"
11180: plane13 = BasePlane(doc, "XY")
11181: stepName = "doc.ProfileSets.Add"
11182: ps14 = doc.ProfileSets.Add()
11183: stepName = "ps14.Profiles.Add"
11184: profile15 = ps14.Profiles.Add(plane13)
11185: stepName = "profile15.Circles2d.AddByCenterRadius"
11186: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
11187: stepName = "profile15.Relations2d.AddFix"
11188: profile15.Relations2d.AddFix(circle16)
11189: stepName = "profile15.Dimensions.Constraint"
11190: profile15.Dimensions.Constraint = False
11191: stepName = "profile15.Dimensions.AddCircularDiameter"
11192: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
11193: stepName = "profile15.End"
11194: validation18 = profile15.[End](12)
11195: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
11196: stepName = "profile15.Visible"
11197: profile15.Visible = False
11198: stepName = "helpers.BodyVolume"
11199: volume20 = BodyVolume(doc)
11200: stepName = "model.ExtrudedCutouts.AddThroughAll"
11201: feature19 = model.ExtrudedCutouts.AddThroughAll(profile15, 1, PlaneSide(plane13, 2, 2))
11202: stepName = "helpers.CheckFeature"
11203: CheckFeature(doc, feature19, volume20, "change", "model.ExtrudedCutouts.AddThroughAll", False)
            Case "E03a"
11205: stepName = "helpers.BasePlane"
11206: plane1 = BasePlane(doc, "XY")
11207: stepName = "doc.ProfileSets.Add"
11208: ps2 = doc.ProfileSets.Add()
11209: stepName = "ps2.Profiles.Add"
11210: profile3 = ps2.Profiles.Add(plane1)
11211: stepName = "profile3.Lines2d.AddBy2Points"
11212: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
11213: stepName = "profile3.Lines2d.AddBy2Points"
11214: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
11215: stepName = "profile3.Lines2d.AddBy2Points"
11216: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
11217: stepName = "profile3.Lines2d.AddBy2Points"
11218: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11219: stepName = "profile3.Relations2d.AddKeypoint"
11220: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11221: stepName = "profile3.Relations2d.AddKeypoint"
11222: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11223: stepName = "profile3.Relations2d.AddKeypoint"
11224: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11225: stepName = "profile3.Relations2d.AddKeypoint"
11226: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11227: stepName = "profile3.Relations2d.AddFix"
11228: profile3.Relations2d.AddFix(line4)
11229: stepName = "profile3.Relations2d.AddFix"
11230: profile3.Relations2d.AddFix(line6)
11231: stepName = "profile3.Dimensions.Constraint"
11232: profile3.Dimensions.Constraint = False
11233: stepName = "profile3.Dimensions.AddLength"
11234: dimension8 = profile3.Dimensions.AddLength(line4)
11235: stepName = "profile3.Dimensions.AddLength"
11236: dimension9 = profile3.Dimensions.AddLength(line5)
11237: stepName = "profile3.End"
11238: validation10 = profile3.[End](12)
11239: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11240: stepName = "profile3.Visible"
11241: profile3.Visible = False
11242: stepName = "helpers.BodyVolume"
11243: volume11 = BodyVolume(doc)
11244: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11245: array205 = TypedArray("Profile", New Object() {profile3})
11246: model = doc.Models.AddFiniteExtrudedProtrusion(1, array205, PlaneSide(plane1, 2, 2), 0.01)
11247: stepName = "helpers.CheckFeature"
11248: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11249: stepName = "model.ExtrudedProtrusions.Item"
11250: feature12 = model.ExtrudedProtrusions.Item(1)
11251: stepName = "helpers.BasePlane"
11252: plane13 = BasePlane(doc, "YZ")
11253: stepName = "doc.RefPlanes.AddParallelByDistance"
11254: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
11255: stepName = "helpers.BasePlane"
11256: plane15 = BasePlane(doc, "YZ")
11257: stepName = "doc.RefPlanes.AddParallelByDistance"
11258: plane16 = doc.RefPlanes.AddParallelByDistance(plane15, 0.03, PlaneSide(plane15, 0, 2))
11259: stepName = "helpers.SplitBody"
11260: SplitBody(doc, model, plane16)
            Case "E03b"
11262: stepName = "helpers.BasePlane"
11263: plane1 = BasePlane(doc, "XY")
11264: stepName = "doc.ProfileSets.Add"
11265: ps2 = doc.ProfileSets.Add()
11266: stepName = "ps2.Profiles.Add"
11267: profile3 = ps2.Profiles.Add(plane1)
11268: stepName = "profile3.Lines2d.AddBy2Points"
11269: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
11270: stepName = "profile3.Lines2d.AddBy2Points"
11271: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
11272: stepName = "profile3.Lines2d.AddBy2Points"
11273: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
11274: stepName = "profile3.Lines2d.AddBy2Points"
11275: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11276: stepName = "profile3.Relations2d.AddKeypoint"
11277: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11278: stepName = "profile3.Relations2d.AddKeypoint"
11279: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11280: stepName = "profile3.Relations2d.AddKeypoint"
11281: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11282: stepName = "profile3.Relations2d.AddKeypoint"
11283: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11284: stepName = "profile3.Relations2d.AddFix"
11285: profile3.Relations2d.AddFix(line4)
11286: stepName = "profile3.Relations2d.AddFix"
11287: profile3.Relations2d.AddFix(line6)
11288: stepName = "profile3.Dimensions.Constraint"
11289: profile3.Dimensions.Constraint = False
11290: stepName = "profile3.Dimensions.AddLength"
11291: dimension8 = profile3.Dimensions.AddLength(line4)
11292: stepName = "profile3.Dimensions.AddLength"
11293: dimension9 = profile3.Dimensions.AddLength(line5)
11294: stepName = "profile3.End"
11295: validation10 = profile3.[End](12)
11296: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11297: stepName = "profile3.Visible"
11298: profile3.Visible = False
11299: stepName = "helpers.BodyVolume"
11300: volume11 = BodyVolume(doc)
11301: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11302: array206 = TypedArray("Profile", New Object() {profile3})
11303: model = doc.Models.AddFiniteExtrudedProtrusion(1, array206, PlaneSide(plane1, 2, 2), 0.01)
11304: stepName = "helpers.CheckFeature"
11305: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11306: stepName = "model.ExtrudedProtrusions.Item"
11307: feature12 = model.ExtrudedProtrusions.Item(1)
11308: stepName = "helpers.BasePlane"
11309: plane13 = BasePlane(doc, "YZ")
11310: stepName = "doc.RefPlanes.AddParallelByDistance"
11311: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
11312: stepName = "helpers.BodyVolume"
11313: volume15 = BodyVolume(doc)
11314: stepName = "helpers.BasePlane"
11315: plane16 = BasePlane(doc, "YZ")
11316: stepName = "doc.RefPlanes.AddParallelByDistance"
11317: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 0, 2))
11318: stepName = "helpers.TrimBody"
11319: TrimBody(model, plane17, 5)
11320: stepName = "helpers.CheckFeature"
11321: CheckFeature(doc, model, volume15, "change", "trim", True)
            Case "E03c"
11323: stepName = "helpers.BasePlane"
11324: plane1 = BasePlane(doc, "XY")
11325: stepName = "doc.ProfileSets.Add"
11326: ps2 = doc.ProfileSets.Add()
11327: stepName = "ps2.Profiles.Add"
11328: profile3 = ps2.Profiles.Add(plane1)
11329: stepName = "profile3.Lines2d.AddBy2Points"
11330: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
11331: stepName = "profile3.Lines2d.AddBy2Points"
11332: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
11333: stepName = "profile3.Lines2d.AddBy2Points"
11334: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
11335: stepName = "profile3.Lines2d.AddBy2Points"
11336: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11337: stepName = "profile3.Relations2d.AddKeypoint"
11338: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11339: stepName = "profile3.Relations2d.AddKeypoint"
11340: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11341: stepName = "profile3.Relations2d.AddKeypoint"
11342: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11343: stepName = "profile3.Relations2d.AddKeypoint"
11344: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11345: stepName = "profile3.Relations2d.AddFix"
11346: profile3.Relations2d.AddFix(line4)
11347: stepName = "profile3.Relations2d.AddFix"
11348: profile3.Relations2d.AddFix(line6)
11349: stepName = "profile3.Dimensions.Constraint"
11350: profile3.Dimensions.Constraint = False
11351: stepName = "profile3.Dimensions.AddLength"
11352: dimension8 = profile3.Dimensions.AddLength(line4)
11353: stepName = "profile3.Dimensions.AddLength"
11354: dimension9 = profile3.Dimensions.AddLength(line5)
11355: stepName = "profile3.End"
11356: validation10 = profile3.[End](12)
11357: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11358: stepName = "profile3.Visible"
11359: profile3.Visible = False
11360: stepName = "helpers.BodyVolume"
11361: volume11 = BodyVolume(doc)
11362: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11363: array207 = TypedArray("Profile", New Object() {profile3})
11364: model = doc.Models.AddFiniteExtrudedProtrusion(1, array207, PlaneSide(plane1, 2, 2), 0.01)
11365: stepName = "helpers.CheckFeature"
11366: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11367: stepName = "model.ExtrudedProtrusions.Item"
11368: feature12 = model.ExtrudedProtrusions.Item(1)
11369: stepName = "helpers.BasePlane"
11370: plane13 = BasePlane(doc, "YZ")
11371: stepName = "doc.RefPlanes.AddParallelByDistance"
11372: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
11373: stepName = "helpers.BodyVolume"
11374: volume15 = BodyVolume(doc)
11375: stepName = "helpers.BasePlane"
11376: plane16 = BasePlane(doc, "YZ")
11377: stepName = "doc.RefPlanes.AddParallelByDistance"
11378: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 0, 2))
11379: stepName = "helpers.TrimBody"
11380: TrimBody(model, plane17, 4)
11381: stepName = "helpers.CheckFeature"
11382: CheckFeature(doc, model, volume15, "change", "trim", True)
            Case "E03d"
11384: stepName = "helpers.BasePlane"
11385: plane1 = BasePlane(doc, "XY")
11386: stepName = "doc.ProfileSets.Add"
11387: ps2 = doc.ProfileSets.Add()
11388: stepName = "ps2.Profiles.Add"
11389: profile3 = ps2.Profiles.Add(plane1)
11390: stepName = "profile3.Lines2d.AddBy2Points"
11391: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
11392: stepName = "profile3.Lines2d.AddBy2Points"
11393: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
11394: stepName = "profile3.Lines2d.AddBy2Points"
11395: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
11396: stepName = "profile3.Lines2d.AddBy2Points"
11397: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11398: stepName = "profile3.Relations2d.AddKeypoint"
11399: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11400: stepName = "profile3.Relations2d.AddKeypoint"
11401: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11402: stepName = "profile3.Relations2d.AddKeypoint"
11403: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11404: stepName = "profile3.Relations2d.AddKeypoint"
11405: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11406: stepName = "profile3.Relations2d.AddFix"
11407: profile3.Relations2d.AddFix(line4)
11408: stepName = "profile3.Relations2d.AddFix"
11409: profile3.Relations2d.AddFix(line6)
11410: stepName = "profile3.Dimensions.Constraint"
11411: profile3.Dimensions.Constraint = False
11412: stepName = "profile3.Dimensions.AddLength"
11413: dimension8 = profile3.Dimensions.AddLength(line4)
11414: stepName = "profile3.Dimensions.AddLength"
11415: dimension9 = profile3.Dimensions.AddLength(line5)
11416: stepName = "profile3.End"
11417: validation10 = profile3.[End](12)
11418: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11419: stepName = "profile3.Visible"
11420: profile3.Visible = False
11421: stepName = "helpers.BodyVolume"
11422: volume11 = BodyVolume(doc)
11423: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11424: array208 = TypedArray("Profile", New Object() {profile3})
11425: model = doc.Models.AddFiniteExtrudedProtrusion(1, array208, PlaneSide(plane1, 2, 2), 0.01)
11426: stepName = "helpers.CheckFeature"
11427: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11428: stepName = "model.ExtrudedProtrusions.Item"
11429: feature12 = model.ExtrudedProtrusions.Item(1)
11430: stepName = "helpers.BasePlane"
11431: plane13 = BasePlane(doc, "YZ")
11432: stepName = "doc.RefPlanes.AddParallelByDistance"
11433: plane14 = doc.RefPlanes.AddParallelByDistance(plane13, 0.03, PlaneSide(plane13, 0, 2))
11434: stepName = "helpers.FaceAt"
11435: face15 = FaceAt(model, 0.05, 0.03, 0.01, 0, 0, 1)
11436: stepName = "helpers.BasePlane"
11437: plane16 = BasePlane(doc, "YZ")
11438: stepName = "doc.RefPlanes.AddParallelByDistance"
11439: plane17 = doc.RefPlanes.AddParallelByDistance(plane16, 0.03, PlaneSide(plane16, 0, 2))
11440: stepName = "helpers.SplitFaceBy"
11441: SplitFaceBy(model, face15, plane17)
            Case "F01a"
11443: stepName = "helpers.BasePlane"
11444: plane1 = BasePlane(doc, "XY")
11445: stepName = "doc.ProfileSets.Add"
11446: ps2 = doc.ProfileSets.Add()
11447: stepName = "ps2.Profiles.Add"
11448: profile3 = ps2.Profiles.Add(plane1)
11449: stepName = "profile3.Lines2d.AddBy2Points"
11450: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11451: stepName = "profile3.Lines2d.AddBy2Points"
11452: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11453: stepName = "profile3.Lines2d.AddBy2Points"
11454: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11455: stepName = "profile3.Lines2d.AddBy2Points"
11456: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11457: stepName = "profile3.Relations2d.AddKeypoint"
11458: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11459: stepName = "profile3.Relations2d.AddKeypoint"
11460: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11461: stepName = "profile3.Relations2d.AddKeypoint"
11462: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11463: stepName = "profile3.Relations2d.AddKeypoint"
11464: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11465: stepName = "profile3.Relations2d.AddFix"
11466: profile3.Relations2d.AddFix(line4)
11467: stepName = "profile3.Relations2d.AddFix"
11468: profile3.Relations2d.AddFix(line6)
11469: stepName = "profile3.Dimensions.Constraint"
11470: profile3.Dimensions.Constraint = False
11471: stepName = "profile3.Dimensions.AddLength"
11472: dimension8 = profile3.Dimensions.AddLength(line4)
11473: stepName = "profile3.Dimensions.AddLength"
11474: dimension9 = profile3.Dimensions.AddLength(line5)
11475: stepName = "profile3.End"
11476: validation10 = profile3.[End](12)
11477: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11478: stepName = "profile3.Visible"
11479: profile3.Visible = False
11480: stepName = "helpers.BodyVolume"
11481: volume11 = BodyVolume(doc)
11482: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11483: array209 = TypedArray("Profile", New Object() {profile3})
11484: model = doc.Models.AddFiniteExtrudedProtrusion(1, array209, PlaneSide(plane1, 2, 2), 0.01)
11485: stepName = "helpers.CheckFeature"
11486: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11487: stepName = "model.ExtrudedProtrusions.Item"
11488: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F01b"
11490: stepName = "helpers.BasePlane"
11491: plane1 = BasePlane(doc, "XY")
11492: stepName = "doc.ProfileSets.Add"
11493: ps2 = doc.ProfileSets.Add()
11494: stepName = "ps2.Profiles.Add"
11495: profile3 = ps2.Profiles.Add(plane1)
11496: stepName = "profile3.Lines2d.AddBy2Points"
11497: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11498: stepName = "profile3.Lines2d.AddBy2Points"
11499: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11500: stepName = "profile3.Lines2d.AddBy2Points"
11501: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11502: stepName = "profile3.Lines2d.AddBy2Points"
11503: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11504: stepName = "profile3.Relations2d.AddKeypoint"
11505: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11506: stepName = "profile3.Relations2d.AddKeypoint"
11507: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11508: stepName = "profile3.Relations2d.AddKeypoint"
11509: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11510: stepName = "profile3.Relations2d.AddKeypoint"
11511: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11512: stepName = "profile3.Relations2d.AddFix"
11513: profile3.Relations2d.AddFix(line4)
11514: stepName = "profile3.Relations2d.AddFix"
11515: profile3.Relations2d.AddFix(line6)
11516: stepName = "profile3.Dimensions.Constraint"
11517: profile3.Dimensions.Constraint = False
11518: stepName = "profile3.Dimensions.AddLength"
11519: dimension8 = profile3.Dimensions.AddLength(line4)
11520: stepName = "profile3.Dimensions.AddLength"
11521: dimension9 = profile3.Dimensions.AddLength(line5)
11522: stepName = "profile3.End"
11523: validation10 = profile3.[End](12)
11524: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11525: stepName = "profile3.Visible"
11526: profile3.Visible = False
11527: stepName = "helpers.BodyVolume"
11528: volume11 = BodyVolume(doc)
11529: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11530: array210 = TypedArray("Profile", New Object() {profile3})
11531: model = doc.Models.AddFiniteExtrudedProtrusion(1, array210, PlaneSide(plane1, 2, 2), 0.012)
11532: stepName = "helpers.CheckFeature"
11533: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11534: stepName = "model.ExtrudedProtrusions.Item"
11535: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F04a"
11537: stepName = "helpers.BasePlane"
11538: plane1 = BasePlane(doc, "XY")
11539: stepName = "doc.ProfileSets.Add"
11540: ps2 = doc.ProfileSets.Add()
11541: stepName = "ps2.Profiles.Add"
11542: profile3 = ps2.Profiles.Add(plane1)
11543: stepName = "profile3.Lines2d.AddBy2Points"
11544: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11545: stepName = "profile3.Lines2d.AddBy2Points"
11546: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11547: stepName = "profile3.Lines2d.AddBy2Points"
11548: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11549: stepName = "profile3.Lines2d.AddBy2Points"
11550: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11551: stepName = "profile3.Relations2d.AddKeypoint"
11552: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11553: stepName = "profile3.Relations2d.AddKeypoint"
11554: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11555: stepName = "profile3.Relations2d.AddKeypoint"
11556: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11557: stepName = "profile3.Relations2d.AddKeypoint"
11558: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11559: stepName = "profile3.Relations2d.AddFix"
11560: profile3.Relations2d.AddFix(line4)
11561: stepName = "profile3.Relations2d.AddFix"
11562: profile3.Relations2d.AddFix(line6)
11563: stepName = "profile3.Dimensions.Constraint"
11564: profile3.Dimensions.Constraint = False
11565: stepName = "profile3.Dimensions.AddLength"
11566: dimension8 = profile3.Dimensions.AddLength(line4)
11567: stepName = "profile3.Dimensions.AddLength"
11568: dimension9 = profile3.Dimensions.AddLength(line5)
11569: stepName = "profile3.End"
11570: validation10 = profile3.[End](12)
11571: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11572: stepName = "profile3.Visible"
11573: profile3.Visible = False
11574: stepName = "helpers.BodyVolume"
11575: volume11 = BodyVolume(doc)
11576: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11577: array211 = TypedArray("Profile", New Object() {profile3})
11578: model = doc.Models.AddFiniteExtrudedProtrusion(1, array211, PlaneSide(plane1, 2, 2), 0.01)
11579: stepName = "helpers.CheckFeature"
11580: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11581: stepName = "model.ExtrudedProtrusions.Item"
11582: feature12 = model.ExtrudedProtrusions.Item(1)
11583: stepName = "helpers.FaceAt"
11584: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
11585: stepName = "doc.RefPlanes.AddParallelByDistance"
11586: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
11587: stepName = "doc.ProfileSets.Add"
11588: ps15 = doc.ProfileSets.Add()
11589: stepName = "ps15.Profiles.Add"
11590: profile16 = ps15.Profiles.Add(plane14)
11591: stepName = "profile16.Holes2d.Add"
11592: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
11593: stepName = "profile16.End"
11594: validation18 = profile16.[End](1)
11595: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
11596: stepName = "profile16.Visible"
11597: profile16.Visible = False
11598: stepName = "doc.HoleDataCollection.Add"
11599: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
11600: stepName = "helpers.BodyVolume"
11601: volume21 = BodyVolume(doc)
11602: stepName = "model.Holes.AddThroughAll"
11603: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
11604: stepName = "helpers.CheckFeature"
11605: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "F04b"
11607: stepName = "helpers.BasePlane"
11608: plane1 = BasePlane(doc, "XY")
11609: stepName = "doc.ProfileSets.Add"
11610: ps2 = doc.ProfileSets.Add()
11611: stepName = "ps2.Profiles.Add"
11612: profile3 = ps2.Profiles.Add(plane1)
11613: stepName = "profile3.Lines2d.AddBy2Points"
11614: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11615: stepName = "profile3.Lines2d.AddBy2Points"
11616: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11617: stepName = "profile3.Lines2d.AddBy2Points"
11618: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11619: stepName = "profile3.Lines2d.AddBy2Points"
11620: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11621: stepName = "profile3.Relations2d.AddKeypoint"
11622: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11623: stepName = "profile3.Relations2d.AddKeypoint"
11624: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11625: stepName = "profile3.Relations2d.AddKeypoint"
11626: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11627: stepName = "profile3.Relations2d.AddKeypoint"
11628: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11629: stepName = "profile3.Relations2d.AddFix"
11630: profile3.Relations2d.AddFix(line4)
11631: stepName = "profile3.Relations2d.AddFix"
11632: profile3.Relations2d.AddFix(line6)
11633: stepName = "profile3.Dimensions.Constraint"
11634: profile3.Dimensions.Constraint = False
11635: stepName = "profile3.Dimensions.AddLength"
11636: dimension8 = profile3.Dimensions.AddLength(line4)
11637: stepName = "profile3.Dimensions.AddLength"
11638: dimension9 = profile3.Dimensions.AddLength(line5)
11639: stepName = "profile3.End"
11640: validation10 = profile3.[End](12)
11641: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11642: stepName = "profile3.Visible"
11643: profile3.Visible = False
11644: stepName = "helpers.BodyVolume"
11645: volume11 = BodyVolume(doc)
11646: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11647: array212 = TypedArray("Profile", New Object() {profile3})
11648: model = doc.Models.AddFiniteExtrudedProtrusion(1, array212, PlaneSide(plane1, 2, 2), 0.01)
11649: stepName = "helpers.CheckFeature"
11650: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11651: stepName = "model.ExtrudedProtrusions.Item"
11652: feature12 = model.ExtrudedProtrusions.Item(1)
11653: stepName = "helpers.FaceAt"
11654: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
11655: stepName = "doc.RefPlanes.AddParallelByDistance"
11656: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
11657: stepName = "doc.ProfileSets.Add"
11658: ps15 = doc.ProfileSets.Add()
11659: stepName = "ps15.Profiles.Add"
11660: profile16 = ps15.Profiles.Add(plane14)
11661: stepName = "profile16.Holes2d.Add"
11662: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
11663: stepName = "profile16.End"
11664: validation18 = profile16.[End](1)
11665: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
11666: stepName = "profile16.Visible"
11667: profile16.Visible = False
11668: stepName = "doc.HoleDataCollection.Add"
11669: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igCounterboreHole"), 0.005, 0.009, 0.003, 0.0, 0.0, 0)
11670: stepName = "helpers.BodyVolume"
11671: volume21 = BodyVolume(doc)
11672: stepName = "model.Holes.AddThroughAll"
11673: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
11674: stepName = "helpers.CheckFeature"
11675: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "F04c"
11677: stepName = "helpers.BasePlane"
11678: plane1 = BasePlane(doc, "XY")
11679: stepName = "doc.ProfileSets.Add"
11680: ps2 = doc.ProfileSets.Add()
11681: stepName = "ps2.Profiles.Add"
11682: profile3 = ps2.Profiles.Add(plane1)
11683: stepName = "profile3.Lines2d.AddBy2Points"
11684: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11685: stepName = "profile3.Lines2d.AddBy2Points"
11686: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11687: stepName = "profile3.Lines2d.AddBy2Points"
11688: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11689: stepName = "profile3.Lines2d.AddBy2Points"
11690: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11691: stepName = "profile3.Relations2d.AddKeypoint"
11692: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11693: stepName = "profile3.Relations2d.AddKeypoint"
11694: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11695: stepName = "profile3.Relations2d.AddKeypoint"
11696: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11697: stepName = "profile3.Relations2d.AddKeypoint"
11698: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11699: stepName = "profile3.Relations2d.AddFix"
11700: profile3.Relations2d.AddFix(line4)
11701: stepName = "profile3.Relations2d.AddFix"
11702: profile3.Relations2d.AddFix(line6)
11703: stepName = "profile3.Dimensions.Constraint"
11704: profile3.Dimensions.Constraint = False
11705: stepName = "profile3.Dimensions.AddLength"
11706: dimension8 = profile3.Dimensions.AddLength(line4)
11707: stepName = "profile3.Dimensions.AddLength"
11708: dimension9 = profile3.Dimensions.AddLength(line5)
11709: stepName = "profile3.End"
11710: validation10 = profile3.[End](12)
11711: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11712: stepName = "profile3.Visible"
11713: profile3.Visible = False
11714: stepName = "helpers.BodyVolume"
11715: volume11 = BodyVolume(doc)
11716: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11717: array213 = TypedArray("Profile", New Object() {profile3})
11718: model = doc.Models.AddFiniteExtrudedProtrusion(1, array213, PlaneSide(plane1, 2, 2), 0.01)
11719: stepName = "helpers.CheckFeature"
11720: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11721: stepName = "model.ExtrudedProtrusions.Item"
11722: feature12 = model.ExtrudedProtrusions.Item(1)
11723: stepName = "helpers.FaceAt"
11724: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
11725: stepName = "doc.RefPlanes.AddParallelByDistance"
11726: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
11727: stepName = "doc.ProfileSets.Add"
11728: ps15 = doc.ProfileSets.Add()
11729: stepName = "ps15.Profiles.Add"
11730: profile16 = ps15.Profiles.Add(plane14)
11731: stepName = "profile16.Holes2d.Add"
11732: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
11733: stepName = "profile16.End"
11734: validation18 = profile16.[End](1)
11735: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
11736: stepName = "profile16.Visible"
11737: profile16.Visible = False
11738: stepName = "doc.HoleDataCollection.Add"
11739: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
11740: stepName = "helpers.BodyVolume"
11741: volume21 = BodyVolume(doc)
11742: stepName = "model.Holes.AddFinite"
11743: hole20 = model.Holes.AddFinite(profile16, 1, 0.006, holedata19)
11744: stepName = "helpers.CheckFeature"
11745: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddFinite", False)
            Case "F04d"
11747: stepName = "helpers.BasePlane"
11748: plane1 = BasePlane(doc, "XY")
11749: stepName = "doc.ProfileSets.Add"
11750: ps2 = doc.ProfileSets.Add()
11751: stepName = "ps2.Profiles.Add"
11752: profile3 = ps2.Profiles.Add(plane1)
11753: stepName = "profile3.Lines2d.AddBy2Points"
11754: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11755: stepName = "profile3.Lines2d.AddBy2Points"
11756: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11757: stepName = "profile3.Lines2d.AddBy2Points"
11758: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11759: stepName = "profile3.Lines2d.AddBy2Points"
11760: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11761: stepName = "profile3.Relations2d.AddKeypoint"
11762: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11763: stepName = "profile3.Relations2d.AddKeypoint"
11764: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11765: stepName = "profile3.Relations2d.AddKeypoint"
11766: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11767: stepName = "profile3.Relations2d.AddKeypoint"
11768: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11769: stepName = "profile3.Relations2d.AddFix"
11770: profile3.Relations2d.AddFix(line4)
11771: stepName = "profile3.Relations2d.AddFix"
11772: profile3.Relations2d.AddFix(line6)
11773: stepName = "profile3.Dimensions.Constraint"
11774: profile3.Dimensions.Constraint = False
11775: stepName = "profile3.Dimensions.AddLength"
11776: dimension8 = profile3.Dimensions.AddLength(line4)
11777: stepName = "profile3.Dimensions.AddLength"
11778: dimension9 = profile3.Dimensions.AddLength(line5)
11779: stepName = "profile3.End"
11780: validation10 = profile3.[End](12)
11781: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11782: stepName = "profile3.Visible"
11783: profile3.Visible = False
11784: stepName = "helpers.BodyVolume"
11785: volume11 = BodyVolume(doc)
11786: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11787: array214 = TypedArray("Profile", New Object() {profile3})
11788: model = doc.Models.AddFiniteExtrudedProtrusion(1, array214, PlaneSide(plane1, 2, 2), 0.01)
11789: stepName = "helpers.CheckFeature"
11790: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11791: stepName = "model.ExtrudedProtrusions.Item"
11792: feature12 = model.ExtrudedProtrusions.Item(1)
11793: stepName = "helpers.FaceAt"
11794: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
11795: stepName = "doc.RefPlanes.AddParallelByDistance"
11796: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
11797: stepName = "doc.ProfileSets.Add"
11798: ps15 = doc.ProfileSets.Add()
11799: stepName = "ps15.Profiles.Add"
11800: profile16 = ps15.Profiles.Add(plane14)
11801: stepName = "profile16.Holes2d.Add"
11802: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
11803: stepName = "profile16.End"
11804: validation18 = profile16.[End](1)
11805: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
11806: stepName = "profile16.Visible"
11807: profile16.Visible = False
11808: stepName = "doc.HoleDataCollection.Add"
11809: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
11810: stepName = "helpers.FaceAt"
11811: face21 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
11812: stepName = "helpers.FaceAt"
11813: face22 = FaceAt(model, 0.0, 0.0, 0.0, 0, 0, -1)
11814: stepName = "helpers.BodyVolume"
11815: volume23 = BodyVolume(doc)
11816: stepName = "model.Holes.AddFromTo"
11817: hole20 = model.Holes.AddFromTo(profile16, face21, face22, holedata19)
11818: stepName = "helpers.CheckFeature"
11819: CheckFeature(doc, hole20, volume23, "change", "model.Holes.AddFromTo", False)
            Case "F04e"
11821: stepName = "helpers.BasePlane"
11822: plane1 = BasePlane(doc, "XY")
11823: stepName = "doc.ProfileSets.Add"
11824: ps2 = doc.ProfileSets.Add()
11825: stepName = "ps2.Profiles.Add"
11826: profile3 = ps2.Profiles.Add(plane1)
11827: stepName = "profile3.Lines2d.AddBy2Points"
11828: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
11829: stepName = "profile3.Lines2d.AddBy2Points"
11830: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
11831: stepName = "profile3.Lines2d.AddBy2Points"
11832: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
11833: stepName = "profile3.Lines2d.AddBy2Points"
11834: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
11835: stepName = "profile3.Relations2d.AddKeypoint"
11836: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
11837: stepName = "profile3.Relations2d.AddKeypoint"
11838: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
11839: stepName = "profile3.Relations2d.AddKeypoint"
11840: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
11841: stepName = "profile3.Relations2d.AddKeypoint"
11842: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
11843: stepName = "profile3.Relations2d.AddFix"
11844: profile3.Relations2d.AddFix(line4)
11845: stepName = "profile3.Relations2d.AddFix"
11846: profile3.Relations2d.AddFix(line6)
11847: stepName = "profile3.Dimensions.Constraint"
11848: profile3.Dimensions.Constraint = False
11849: stepName = "profile3.Dimensions.AddLength"
11850: dimension8 = profile3.Dimensions.AddLength(line4)
11851: stepName = "profile3.Dimensions.AddLength"
11852: dimension9 = profile3.Dimensions.AddLength(line5)
11853: stepName = "profile3.End"
11854: validation10 = profile3.[End](12)
11855: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
11856: stepName = "profile3.Visible"
11857: profile3.Visible = False
11858: stepName = "helpers.BodyVolume"
11859: volume11 = BodyVolume(doc)
11860: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11861: array215 = TypedArray("Profile", New Object() {profile3})
11862: model = doc.Models.AddFiniteExtrudedProtrusion(1, array215, PlaneSide(plane1, 2, 2), 0.01)
11863: stepName = "helpers.CheckFeature"
11864: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11865: stepName = "model.ExtrudedProtrusions.Item"
11866: feature12 = model.ExtrudedProtrusions.Item(1)
11867: stepName = "helpers.FaceAt"
11868: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
11869: stepName = "doc.RefPlanes.AddParallelByDistance"
11870: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
11871: stepName = "doc.ProfileSets.Add"
11872: ps15 = doc.ProfileSets.Add()
11873: stepName = "ps15.Profiles.Add"
11874: profile16 = ps15.Profiles.Add(plane14)
11875: stepName = "profile16.Holes2d.Add"
11876: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
11877: stepName = "profile16.End"
11878: validation18 = profile16.[End](1)
11879: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
11880: stepName = "profile16.Visible"
11881: profile16.Visible = False
11882: stepName = "doc.HoleDataCollection.Add"
11883: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 118)
11884: stepName = "helpers.BodyVolume"
11885: volume21 = BodyVolume(doc)
11886: stepName = "model.Holes.AddFinite"
11887: hole20 = model.Holes.AddFinite(profile16, 1, 0.006, holedata19)
11888: stepName = "helpers.CheckFeature"
11889: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddFinite", False)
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
11903: stepName = "helpers.BasePlane"
11904: plane1 = BasePlane(doc, "XZ")
11905: stepName = "doc.ProfileSets.Add"
11906: ps2 = doc.ProfileSets.Add()
11907: stepName = "ps2.Profiles.Add"
11908: profile3 = ps2.Profiles.Add(plane1)
11909: stepName = "profile3.Lines2d.AddBy2Points"
11910: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.0, 0.0, 0), Coordinate(profile3, 0.04, 0.0, 0.0, 1))
11911: stepName = "profile3.Dimensions.Constraint"
11912: profile3.Dimensions.Constraint = False
11913: stepName = "profile3.Dimensions.AddLength"
11914: dimension5 = profile3.Dimensions.AddLength(line4)
11915: stepName = "profile3.Lines2d.AddBy2Points"
11916: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.0, 0.0, 0), Coordinate(profile3, 0.04, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.0, 0.005, 0), Coordinate(profile3, 0.04, 0.0, 0.005, 1))
11917: stepName = "profile3.Dimensions.Constraint"
11918: profile3.Dimensions.Constraint = False
11919: stepName = "profile3.Dimensions.AddLength"
11920: dimension7 = profile3.Dimensions.AddLength(line6)
11921: stepName = "profile3.Lines2d.AddBy2Points"
11922: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.0, 0.005, 0), Coordinate(profile3, 0.04, 0.0, 0.005, 1), Coordinate(profile3, 0.005, 0.0, 0.005, 0), Coordinate(profile3, 0.005, 0.0, 0.005, 1))
11923: stepName = "profile3.Dimensions.Constraint"
11924: profile3.Dimensions.Constraint = False
11925: stepName = "profile3.Dimensions.AddLength"
11926: dimension9 = profile3.Dimensions.AddLength(line8)
11927: stepName = "profile3.Lines2d.AddBy2Points"
11928: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.0, 0.005, 0), Coordinate(profile3, 0.005, 0.0, 0.005, 1), Coordinate(profile3, 0.005, 0.0, 0.03, 0), Coordinate(profile3, 0.005, 0.0, 0.03, 1))
11929: stepName = "profile3.Dimensions.Constraint"
11930: profile3.Dimensions.Constraint = False
11931: stepName = "profile3.Dimensions.AddLength"
11932: dimension11 = profile3.Dimensions.AddLength(line10)
11933: stepName = "profile3.Lines2d.AddBy2Points"
11934: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.0, 0.03, 0), Coordinate(profile3, 0.005, 0.0, 0.03, 1), Coordinate(profile3, 0.0, 0.0, 0.03, 0), Coordinate(profile3, 0.0, 0.0, 0.03, 1))
11935: stepName = "profile3.Dimensions.Constraint"
11936: profile3.Dimensions.Constraint = False
11937: stepName = "profile3.Dimensions.AddLength"
11938: dimension13 = profile3.Dimensions.AddLength(line12)
11939: stepName = "profile3.Lines2d.AddBy2Points"
11940: line14 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.03, 0), Coordinate(profile3, 0.0, 0.0, 0.03, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
11941: stepName = "profile3.Dimensions.Constraint"
11942: profile3.Dimensions.Constraint = False
11943: stepName = "profile3.Dimensions.AddLength"
11944: dimension15 = profile3.Dimensions.AddLength(line14)
11945: stepName = "profile3.Relations2d.AddKeypoint"
11946: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
11947: stepName = "profile3.Relations2d.AddKeypoint"
11948: profile3.Relations2d.AddKeypoint(line6, 1, line8, 0)
11949: stepName = "profile3.Relations2d.AddKeypoint"
11950: profile3.Relations2d.AddKeypoint(line8, 1, line10, 0)
11951: stepName = "profile3.Relations2d.AddKeypoint"
11952: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
11953: stepName = "profile3.Relations2d.AddKeypoint"
11954: profile3.Relations2d.AddKeypoint(line12, 1, line14, 0)
11955: stepName = "profile3.Relations2d.AddFix"
11956: profile3.Relations2d.AddFix(line4)
11957: stepName = "profile3.End"
11958: validation16 = profile3.[End](12)
11959: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
11960: stepName = "profile3.Visible"
11961: profile3.Visible = False
11962: stepName = "helpers.BodyVolume"
11963: volume17 = BodyVolume(doc)
11964: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
11965: array216 = TypedArray("Profile", New Object() {profile3})
11966: model = doc.Models.AddFiniteExtrudedProtrusion(1, array216, PlaneSide(plane1, 1, 2), 0.03)
11967: stepName = "helpers.CheckFeature"
11968: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
11969: stepName = "model.ExtrudedProtrusions.Item"
11970: feature18 = model.ExtrudedProtrusions.Item(1)
11971: stepName = "helpers.FaceAt"
11972: face19 = FaceAt(model, 0.025, 0.015, 0.005, 0, 0, 1)
11973: stepName = "doc.RefPlanes.AddParallelByDistance"
11974: plane20 = doc.RefPlanes.AddParallelByDistance(face19, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
11975: stepName = "doc.ProfileSets.Add"
11976: ps21 = doc.ProfileSets.Add()
11977: stepName = "ps21.Profiles.Add"
11978: profile22 = ps21.Profiles.Add(plane20)
11979: stepName = "profile22.Holes2d.Add"
11980: point23 = profile22.Holes2d.Add(Coordinate(profile22, 0.025, 0.015, 0.005, 0), Coordinate(profile22, 0.025, 0.015, 0.005, 1))
11981: stepName = "profile22.End"
11982: validation24 = profile22.[End](1)
11983: If CInt(validation24) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation24))
11984: stepName = "profile22.Visible"
11985: profile22.Visible = False
11986: stepName = "doc.HoleDataCollection.Add"
11987: holedata25 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
11988: stepName = "helpers.BodyVolume"
11989: volume27 = BodyVolume(doc)
11990: stepName = "model.Holes.AddThroughAll"
11991: hole26 = model.Holes.AddThroughAll(profile22, 1, holedata25)
11992: stepName = "helpers.CheckFeature"
11993: CheckFeature(doc, hole26, volume27, "change", "model.Holes.AddThroughAll", False)
            Case "D05a"
            Case "D06a"
11996: stepName = "helpers.BasePlane"
11997: plane1 = BasePlane(doc, "XY")
11998: stepName = "doc.ProfileSets.Add"
11999: ps2 = doc.ProfileSets.Add()
12000: stepName = "ps2.Profiles.Add"
12001: profile3 = ps2.Profiles.Add(plane1)
12002: stepName = "profile3.Lines2d.AddBy2Points"
12003: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
12004: stepName = "profile3.Dimensions.Constraint"
12005: profile3.Dimensions.Constraint = False
12006: stepName = "profile3.Dimensions.AddLength"
12007: dimension5 = profile3.Dimensions.AddLength(line4)
12008: stepName = "profile3.Lines2d.AddBy2Points"
12009: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.02, 0.0, 0), Coordinate(profile3, 0.06, 0.02, 0.0, 1))
12010: stepName = "profile3.Dimensions.Constraint"
12011: profile3.Dimensions.Constraint = False
12012: stepName = "profile3.Dimensions.AddLength"
12013: dimension7 = profile3.Dimensions.AddLength(line6)
12014: stepName = "profile3.Lines2d.AddBy2Points"
12015: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.02, 0.0, 0), Coordinate(profile3, 0.06, 0.02, 0.0, 1), Coordinate(profile3, 0.04, 0.04, 0.0, 0), Coordinate(profile3, 0.04, 0.04, 0.0, 1))
12016: stepName = "profile3.Dimensions.Constraint"
12017: profile3.Dimensions.Constraint = False
12018: stepName = "profile3.Dimensions.AddLength"
12019: dimension9 = profile3.Dimensions.AddLength(line8)
12020: stepName = "profile3.Lines2d.AddBy2Points"
12021: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.04, 0.0, 0), Coordinate(profile3, 0.04, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
12022: stepName = "profile3.Dimensions.Constraint"
12023: profile3.Dimensions.Constraint = False
12024: stepName = "profile3.Dimensions.AddLength"
12025: dimension11 = profile3.Dimensions.AddLength(line10)
12026: stepName = "profile3.Lines2d.AddBy2Points"
12027: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
12028: stepName = "profile3.Dimensions.Constraint"
12029: profile3.Dimensions.Constraint = False
12030: stepName = "profile3.Dimensions.AddLength"
12031: dimension13 = profile3.Dimensions.AddLength(line12)
12032: stepName = "profile3.Relations2d.AddKeypoint"
12033: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
12034: stepName = "profile3.Relations2d.AddKeypoint"
12035: profile3.Relations2d.AddKeypoint(line6, 1, line8, 0)
12036: stepName = "profile3.Relations2d.AddKeypoint"
12037: profile3.Relations2d.AddKeypoint(line8, 1, line10, 0)
12038: stepName = "profile3.Relations2d.AddKeypoint"
12039: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
12040: stepName = "profile3.Relations2d.AddFix"
12041: profile3.Relations2d.AddFix(line4)
12042: stepName = "profile3.End"
12043: validation14 = profile3.[End](12)
12044: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
12045: stepName = "profile3.Visible"
12046: profile3.Visible = False
12047: stepName = "helpers.BodyVolume"
12048: volume15 = BodyVolume(doc)
12049: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12050: array217 = TypedArray("Profile", New Object() {profile3})
12051: model = doc.Models.AddFiniteExtrudedProtrusion(1, array217, PlaneSide(plane1, 2, 2), 0.01)
12052: stepName = "helpers.CheckFeature"
12053: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12054: stepName = "model.ExtrudedProtrusions.Item"
12055: feature16 = model.ExtrudedProtrusions.Item(1)
12056: stepName = "helpers.FaceAt"
12057: face17 = FaceAt(model, 0.02, 0.02, 0.01, 0, 0, 1)
12058: stepName = "doc.RefPlanes.AddParallelByDistance"
12059: plane18 = doc.RefPlanes.AddParallelByDistance(face17, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
12060: stepName = "doc.ProfileSets.Add"
12061: ps19 = doc.ProfileSets.Add()
12062: stepName = "ps19.Profiles.Add"
12063: profile20 = ps19.Profiles.Add(plane18)
12064: stepName = "profile20.Holes2d.Add"
12065: point21 = profile20.Holes2d.Add(Coordinate(profile20, 0.02, 0.02, 0.01, 0), Coordinate(profile20, 0.02, 0.02, 0.01, 1))
12066: stepName = "profile20.End"
12067: validation22 = profile20.[End](1)
12068: If CInt(validation22) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation22))
12069: stepName = "profile20.Visible"
12070: profile20.Visible = False
12071: stepName = "doc.HoleDataCollection.Add"
12072: holedata23 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.01, 0.0, 0.0, 0.0, 0.0, 0)
12073: stepName = "helpers.BodyVolume"
12074: volume25 = BodyVolume(doc)
12075: stepName = "model.Holes.AddThroughAll"
12076: hole24 = model.Holes.AddThroughAll(profile20, 1, holedata23)
12077: stepName = "helpers.CheckFeature"
12078: CheckFeature(doc, hole24, volume25, "change", "model.Holes.AddThroughAll", False)
            Case "D08a"
            Case "D08b"
            Case "D09a"
            Case "D09b"
            Case "F10a-block"
12084: stepName = "helpers.BasePlane"
12085: plane1 = BasePlane(doc, "XY")
12086: stepName = "doc.ProfileSets.Add"
12087: ps2 = doc.ProfileSets.Add()
12088: stepName = "ps2.Profiles.Add"
12089: profile3 = ps2.Profiles.Add(plane1)
12090: stepName = "profile3.Lines2d.AddBy2Points"
12091: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
12092: stepName = "profile3.Lines2d.AddBy2Points"
12093: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
12094: stepName = "profile3.Lines2d.AddBy2Points"
12095: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12096: stepName = "profile3.Lines2d.AddBy2Points"
12097: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12098: stepName = "profile3.Relations2d.AddKeypoint"
12099: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12100: stepName = "profile3.Relations2d.AddKeypoint"
12101: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12102: stepName = "profile3.Relations2d.AddKeypoint"
12103: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12104: stepName = "profile3.Relations2d.AddKeypoint"
12105: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12106: stepName = "profile3.Relations2d.AddFix"
12107: profile3.Relations2d.AddFix(line4)
12108: stepName = "profile3.Relations2d.AddFix"
12109: profile3.Relations2d.AddFix(line6)
12110: stepName = "profile3.Dimensions.Constraint"
12111: profile3.Dimensions.Constraint = False
12112: stepName = "profile3.Dimensions.AddLength"
12113: dimension8 = profile3.Dimensions.AddLength(line4)
12114: stepName = "profile3.Dimensions.AddLength"
12115: dimension9 = profile3.Dimensions.AddLength(line5)
12116: stepName = "profile3.End"
12117: validation10 = profile3.[End](12)
12118: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12119: stepName = "profile3.Visible"
12120: profile3.Visible = False
12121: stepName = "helpers.BodyVolume"
12122: volume11 = BodyVolume(doc)
12123: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12124: array218 = TypedArray("Profile", New Object() {profile3})
12125: model = doc.Models.AddFiniteExtrudedProtrusion(1, array218, PlaneSide(plane1, 2, 2), 0.01)
12126: stepName = "helpers.CheckFeature"
12127: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12128: stepName = "model.ExtrudedProtrusions.Item"
12129: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "F10a-pin"
12131: stepName = "helpers.BasePlane"
12132: plane1 = BasePlane(doc, "XY")
12133: stepName = "doc.ProfileSets.Add"
12134: ps2 = doc.ProfileSets.Add()
12135: stepName = "ps2.Profiles.Add"
12136: profile3 = ps2.Profiles.Add(plane1)
12137: stepName = "profile3.Circles2d.AddByCenterRadius"
12138: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
12139: stepName = "profile3.Relations2d.AddFix"
12140: profile3.Relations2d.AddFix(circle4)
12141: stepName = "profile3.Dimensions.Constraint"
12142: profile3.Dimensions.Constraint = False
12143: stepName = "profile3.Dimensions.AddCircularDiameter"
12144: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
12145: stepName = "profile3.End"
12146: validation6 = profile3.[End](12)
12147: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
12148: stepName = "profile3.Visible"
12149: profile3.Visible = False
12150: stepName = "helpers.BodyVolume"
12151: volume7 = BodyVolume(doc)
12152: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12153: array219 = TypedArray("Profile", New Object() {profile3})
12154: model = doc.Models.AddFiniteExtrudedProtrusion(1, array219, PlaneSide(plane1, 2, 2), 0.02)
12155: stepName = "helpers.CheckFeature"
12156: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12157: stepName = "model.ExtrudedProtrusions.Item"
12158: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "D09a-D09-part"
12160: stepName = "helpers.BasePlane"
12161: plane1 = BasePlane(doc, "XY")
12162: stepName = "doc.ProfileSets.Add"
12163: ps2 = doc.ProfileSets.Add()
12164: stepName = "ps2.Profiles.Add"
12165: profile3 = ps2.Profiles.Add(plane1)
12166: stepName = "profile3.Lines2d.AddBy2Points"
12167: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
12168: stepName = "profile3.Lines2d.AddBy2Points"
12169: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
12170: stepName = "profile3.Lines2d.AddBy2Points"
12171: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12172: stepName = "profile3.Lines2d.AddBy2Points"
12173: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12174: stepName = "profile3.Relations2d.AddKeypoint"
12175: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12176: stepName = "profile3.Relations2d.AddKeypoint"
12177: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12178: stepName = "profile3.Relations2d.AddKeypoint"
12179: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12180: stepName = "profile3.Relations2d.AddKeypoint"
12181: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12182: stepName = "profile3.Relations2d.AddFix"
12183: profile3.Relations2d.AddFix(line4)
12184: stepName = "profile3.Relations2d.AddFix"
12185: profile3.Relations2d.AddFix(line6)
12186: stepName = "profile3.Dimensions.Constraint"
12187: profile3.Dimensions.Constraint = False
12188: stepName = "profile3.Dimensions.AddLength"
12189: dimension8 = profile3.Dimensions.AddLength(line4)
12190: stepName = "profile3.Dimensions.AddLength"
12191: dimension9 = profile3.Dimensions.AddLength(line5)
12192: stepName = "profile3.End"
12193: validation10 = profile3.[End](12)
12194: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12195: stepName = "profile3.Visible"
12196: profile3.Visible = False
12197: stepName = "helpers.BodyVolume"
12198: volume11 = BodyVolume(doc)
12199: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12200: array220 = TypedArray("Profile", New Object() {profile3})
12201: model = doc.Models.AddFiniteExtrudedProtrusion(1, array220, PlaneSide(plane1, 2, 2), 0.01)
12202: stepName = "helpers.CheckFeature"
12203: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12204: stepName = "model.ExtrudedProtrusions.Item"
12205: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "D09b-D09-part"
12207: stepName = "helpers.BasePlane"
12208: plane1 = BasePlane(doc, "XY")
12209: stepName = "doc.ProfileSets.Add"
12210: ps2 = doc.ProfileSets.Add()
12211: stepName = "ps2.Profiles.Add"
12212: profile3 = ps2.Profiles.Add(plane1)
12213: stepName = "profile3.Lines2d.AddBy2Points"
12214: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
12215: stepName = "profile3.Lines2d.AddBy2Points"
12216: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
12217: stepName = "profile3.Lines2d.AddBy2Points"
12218: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
12219: stepName = "profile3.Lines2d.AddBy2Points"
12220: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
12221: stepName = "profile3.Relations2d.AddKeypoint"
12222: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
12223: stepName = "profile3.Relations2d.AddKeypoint"
12224: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
12225: stepName = "profile3.Relations2d.AddKeypoint"
12226: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
12227: stepName = "profile3.Relations2d.AddKeypoint"
12228: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
12229: stepName = "profile3.Relations2d.AddFix"
12230: profile3.Relations2d.AddFix(line4)
12231: stepName = "profile3.Relations2d.AddFix"
12232: profile3.Relations2d.AddFix(line6)
12233: stepName = "profile3.Dimensions.Constraint"
12234: profile3.Dimensions.Constraint = False
12235: stepName = "profile3.Dimensions.AddLength"
12236: dimension8 = profile3.Dimensions.AddLength(line4)
12237: stepName = "profile3.Dimensions.AddLength"
12238: dimension9 = profile3.Dimensions.AddLength(line5)
12239: stepName = "profile3.End"
12240: validation10 = profile3.[End](12)
12241: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
12242: stepName = "profile3.Visible"
12243: profile3.Visible = False
12244: stepName = "helpers.BodyVolume"
12245: volume11 = BodyVolume(doc)
12246: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
12247: array221 = TypedArray("Profile", New Object() {profile3})
12248: model = doc.Models.AddFiniteExtrudedProtrusion(1, array221, PlaneSide(plane1, 2, 2), 0.01)
12249: stepName = "helpers.CheckFeature"
12250: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
12251: stepName = "model.ExtrudedProtrusions.Item"
12252: feature12 = model.ExtrudedProtrusions.Item(1)
            Case Else
12254: Throw New Exception("No emitted design: " & id)
        End Select
        Catch ex As Exception
12257: If flangeDiagnosticText <> "" Then LogMessage(id & ": " & flangeDiagnosticText)
12258: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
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
12269: Return ConvertLibrary(DirectCast(library, System.Runtime.InteropServices.ComTypes.ITypeLib))
    End Function
    Public Shared Function ConvertLibrary(ByVal library As System.Runtime.InteropServices.ComTypes.ITypeLib) As System.Reflection.Assembly
12272: Dim name As String = System.Runtime.InteropServices.Marshal.GetTypeLibName(library)
12273: If Cache.ContainsKey(name) Then Return Cache(name)
12274: Dim converter As New System.Runtime.InteropServices.TypeLibConverter()
12275: Dim result As System.Reflection.Assembly = converter.ConvertTypeLibToAssembly(library, "Interop." & name & ".dll", System.Runtime.InteropServices.TypeLibImporterFlags.None, New InteropSink(), Nothing, Nothing, "Interop." & name, Nothing)
        Cache.Add(name, result)
12277: Return result
    End Function
End Class

'@
Add-Type -TypeDefinition $source -Language VisualBasic -ReferencedAssemblies 'System.dll','System.Core.dll','Microsoft.VisualBasic.dll','System.Web.Extensions.dll'
$designs = @'
[{"id":"P01a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P01b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":7200,"bbox":[[-10,-15,0],[10,15,12]]}},{"id":"P02a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":62831.85,"bbox":[[-30,-30,0],[30,30,40]]}},{"id":"P02b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":47123.89,"bbox":[[null,null,0],[null,null,40]],"hints":[{"bbox":[[null,null,-40],[null,null,0]],"text":"It sits below the XY plane (upside down). Fig. 2 shows how to keep it above."}]}},{"id":"P03a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5803.65,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P03b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5671.7,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P04a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5991.42,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P04b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5980.69,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P04c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5982.83,"bbox":[[-10,-15,0],[10,15,10]],"hints":[{"volume":5961.36,"text":"Both edges look like R3, so it was probably made from P04b. Open P04a (R2), add the second edge to the same fillet, and Save As P04c."}]}},{"id":"P04d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":null,"bbox":[[-10,-15,0],[10,15,10]],"manual":"How the radius changes between the two ends is up to the app, so we compare the volume by hand (about 5990.7 mm\u00b3 if the radius grows evenly from R1 at the bottom to R3 at the top)."}},{"id":"P04e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":null,"bbox":[[-10,-15,0],[10,15,10]],"manual":"By symmetry, the evenly varying fillet has the same volume as P04d (about 5990.7 mm\u00b3), so we compare the volume by hand."}},{"id":"P05a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5990,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P05b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5977.5,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P05c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5980,"bbox":[[-10,-15,0],[10,15,10]],"hints":[{"volume":5960,"text":"Both distances look like 2. Distance 1 is 1, Distance 2 is 2."}]}},{"id":"P05d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5980,"bbox":[[-10,-15,0],[10,15,10]],"manual":"Flip swaps the 1 and the 2 between the faces, so its numbers match your P05c on purpose; we check by hand that the 2 is on the other face. P05d must not be the same as P05c.","hints":[{"volume":5960,"text":"Both distances look like 2. Distance 1 is 1, Distance 2 is 2."}]}},{"id":"P05e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5976.91,"bbox":[[-10,-15,0],[10,15,10]],"hints":[{"volume":5930.72,"text":"The cut is 2 \u00d7 3.46, not 2 \u00d7 1.15: the angle looks like 60\u00b0, or it was measured from the other face. Check the Angle is 30; if it is, write on the card that the app measured it from the other face."},{"volume":5960,"text":"Both sides of the cut look like 2: the angle may still be 45\u00b0. Set the Angle to 30."}]}},{"id":"P05f","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5976.91,"bbox":[[-10,-15,0],[10,15,10]],"manual":"Flip moves the 2 to the other face, so its numbers match your P05e on purpose; we check by hand that the 2 runs along the other face. P05f must not be the same as P05e.","hints":[{"volume":5930.72,"text":"The cut is 2 \u00d7 3.46, not 2 \u00d7 1.15: the angle looks like 60\u00b0, or it was measured from the other face. Check the Angle is 30; if it is, write on the card that the app measured it from the other face."},{"volume":5960,"text":"Both sides of the cut look like 2: the angle may still be 45\u00b0. Set the Angle to 30."}]}},{"id":"P06a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":2098.5,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P06b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":2672,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P07a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":11623.01,"bbox":[[0,0,0],[60,40,5]]}},{"id":"P07b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":11497.35,"bbox":[[0,0,0],[60,40,5]]}},{"id":"P08a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":13288.94,"bbox":[[-30,-30,0],[30,30,5]]}},{"id":"P08b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":13006.19,"bbox":[[-30,-30,0],[30,30,5]]}},{"id":"P09a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6250,"bbox":[[-10,-20,0],[10,20,10]]}},{"id":"P09b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6300,"bbox":[[-10,-20,0],[10,20,10]]}},{"id":"P10a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":825.71}},{"id":"P10b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":1290.17}},{"id":"P11a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"bbox":[[-10,-10,0],[10,10,30]]}},{"id":"P11b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"bbox":[[-10,-10,0],[10,10,40]]}},{"id":"P12a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"size":[20,30,10]}},{"id":"P12b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":9375,"size":[25,30,12.5]}},{"id":"P13a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":392.7,"bbox":[[-5,-5,15],[5,5,20]]}},{"id":"P13b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":392.7,"bbox":[[-5,-5,20],[5,5,25]]}},{"id":"P14a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":299.43}},{"id":"P14b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":318.09}},{"id":"P15a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P15b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P16a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":392.7,"size":[5,5,20]}},{"id":"S01a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":12000,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S01b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2.5,"bend_radius":1,"k_factor":0.44},"volume":15000,"bbox":[[0,0,0],[100,60,2.5]]}},{"id":"S02a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32,"bbox":[[0,0,0],[100,null,20]]}},{"id":"S02b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":16428.32,"bbox":[[0,0,0],[100,null,25]]}},{"id":"S02c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"The volume depends on the option you picked; we compare it by hand."}},{"id":"S02d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"The volume depends on the option you picked; we compare it by hand."}},{"id":"S02e","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"The volume depends on the option you picked; we compare it by hand."}},{"id":"S02f","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[100,null,20]],"manual":"A part-width flange adds bend reliefs at its ends; we compare it by hand."}},{"id":"S02g","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[100,null,20]],"manual":"A part-width flange adds bend reliefs at its ends; we compare it by hand."}},{"id":"S02h","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32,"bbox":[[0,0,0],[100,null,20]],"manual":"The relief depth doesn't change this part's shape, so we check the setting in the file by hand."}},{"id":"S02i","scripted":false,"why_not":"Installed ordered Solid Edge 2026 has no bend-transition choice for a flange: probed on a real install (2026-11-22) the members of Flange (50), MultiEdgeFlange (59) and ContourFlange (64), the 26 arguments of MultiEdgeFlanges.Add and Flanges.Add, and the 26 sheet-metal rules of the document; none selects how the bends of a flange meet (the only member with Transition in its name on the sheet-metal document switches the solution manager), and a COM setter probe of a BendTransition member was rejected","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"We check the bend transition by hand."}},{"id":"S03a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03e","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03f","scripted":false,"why_not":"Probed 2026 CE full-width/default round bend relief with the specified circular corner relief leaves this twin identical to S03a (volume, faces, bounds and vertex fingerprint); cannot satisfy differs_from while preserving the requested defaults","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S04a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":16970.8}},{"id":"S04b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":17027.88}},{"id":"S04c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"A double hem has values the recipe leaves as they come; we check it by hand.","differs_from":"a"}},{"id":"S04d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"A teardrop hem has values the recipe leaves as they come; we check it by hand.","differs_from":"a"}},{"id":"S04e","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"A rolled hem has values the recipe leaves as they come; we check it by hand.","differs_from":"a"}},{"id":"S04f","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":16970.8,"manual":"Folding the hem the other way keeps the same size and volume, so we check the direction in the file by hand."}},{"id":"S04g","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"A longer hem has values the recipe leaves as they come; we check it by hand.","differs_from":"a"}},{"id":"S05a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}],"flat":[116.95,76.95]}},{"id":"S06a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32}},{"id":"S06b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32}},{"id":"S06c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32,"manual":"The relief width doesn't change this part's size or volume, so we check the setting in the file by hand."}},{"id":"S06d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32,"manual":"The relief shape doesn't change this part's size or volume, so we check the setting in the file by hand."}},{"id":"S07a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11996.14,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S07b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11989.27,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S07c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11984.55,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S13a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11943.45,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S13b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11830.35,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S13c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11660.71,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S13d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11660.71,"bbox":[[0,0,0],[100,60,2]],"flat":[100,60]}},{"id":"A01a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A01b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A01c","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A01d","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A01e","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A02a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A02b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A03a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A03b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A04a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A04b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A05a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A05b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A06a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A06b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A07a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A07b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A08a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A08b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A09a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A09b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A10a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A10b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"S08a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"manual":"The size depends on which side the thickness went; we compare it by hand."}},{"id":"S08b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"manual":"The size depends on which side the thickness went; we compare it by hand."}},{"id":"S09a","scripted":false,"why_not":"Contour flange on an existing edge: no working call on Solid Edge 2026 in ordered sheet metal (z87, 2026-11-23, own hidden instance, 8 probe runs). ContourFlanges.Add has no edge argument (the edge comes from the profile start and the optional chained edge set); Add, AddEx and Add3 (with the key-point arguments) return E_FAIL with the chained edge set missing, as a typed Edge[] or as the single edge, and RPC_E_SERVERFAULT with an Object[]; tried with extent to end of edge (14) and finite (13), both projection sides, bend relief square/none and corner relief none/closed from FlangeFeatureConstants, explicit neutral factor, close-corner and mitre arguments, and the open up-20-then-10 profile on the end plane at x = 0, on a parallel plane, on a plane normal to the edge, starting at z = 0 or 2, with the wall on either side of the edge and the lip toward +Y or -Y, with and without the profile check; AddSync and AddSyncEx are the synchronous-mode calls (E_POINTER or the same fault in ordered mode). The same profile builds as a base contour flange (Models.AddBaseContourFlange, used for S08), so the failure is the edge-attached call; two stacked flanges would give the C shape but not a contour flange, so the recipe is not built that way","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"bbox":[[0,null,0],[100,null,null]],"manual":"The flange shape depends on the edge options; we compare it by hand."}},{"id":"S09b","scripted":false,"why_not":"Contour flange on an existing edge: no working call on Solid Edge 2026 in ordered sheet metal (z87, 2026-11-23, own hidden instance, 8 probe runs). ContourFlanges.Add has no edge argument (the edge comes from the profile start and the optional chained edge set); Add, AddEx and Add3 (with the key-point arguments) return E_FAIL with the chained edge set missing, as a typed Edge[] or as the single edge, and RPC_E_SERVERFAULT with an Object[]; tried with extent to end of edge (14) and finite (13), both projection sides, bend relief square/none and corner relief none/closed from FlangeFeatureConstants, explicit neutral factor, close-corner and mitre arguments, and the open up-20-then-10 profile on the end plane at x = 0, on a parallel plane, on a plane normal to the edge, starting at z = 0 or 2, with the wall on either side of the edge and the lip toward +Y or -Y, with and without the profile check; AddSync and AddSyncEx are the synchronous-mode calls (E_POINTER or the same fault in ordered mode). The same profile builds as a base contour flange (Models.AddBaseContourFlange, used for S08), so the failure is the edge-attached call; two stacked flanges would give the C shape but not a contour flange, so the recipe is not built that way","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"bbox":[[0,null,0],[100,null,null]],"manual":"The flange shape depends on the edge options; we compare it by hand."}},{"id":"S10a","scripted":false,"why_not":"Probed on Solid Edge 2026: Bends.Add takes one bend-line profile sketched on a flat face, an angle, a fixed side, a moving side and a direction, and folds that one sheet about the line (a 100 x 60 plate with a line at y 30 folded 90 degrees gave bounds y 28.477 to 60, z 0 to 31.523); Tabs has only AddTab (one more flat face), and no member of Bends, Tabs, Flanges, ContourFlanges or Unbends takes two separate faces and joins them with a bend","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"bbox":[[0,0,0],[100,null,30]],"manual":"The bend depends on its options; we compare it by hand."}},{"id":"S11a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"volume":15390.62,"bbox":[[0,0,0],[100,76.95,2]]}},{"id":"S11b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"volume":15428.32,"bbox":[[0,0,0],[100,null,20]]}},{"id":"S12a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"volume":14780.78,"bbox":[[0,0,0],[100,null,20]]}},{"id":"S14a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{}},{"id":"S15a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{}},{"id":"S15b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{}},{"id":"X01a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":2000,"bbox":[[0,0,0],[50,10,5]]}},{"id":"X01b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":2000,"bbox":[[0,0,0],[50,10,5]]}},{"id":"X01c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":1000,"bbox":[[30,0,0],[50,10,5]]}},{"id":"X02a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5607.3,"bbox":[[-20,-15,0],[20,15,5]],"hints":[{"volume":6000,"text":"The block is solid: the extrude took the disc too. Take only the region between the circle and the rectangle."}]}},{"id":"X02b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":392.7,"bbox":[[-5,-5,0],[5,5,5]]}},{"id":"X02c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-20,-15,0],[20,15,5]]}},{"id":"X03a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":500,"bbox":[[20,10,0],[30,20,5]]}},{"id":"X03b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":3000,"bbox":[[0,0,0],[30,20,5]]}},{"id":"X03c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5500,"bbox":[[0,0,0],[50,30,5]]}},{"id":"X04a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6500,"bbox":[[-10,-15,0],[10,15,15]]}},{"id":"X04b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5700,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"X05a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[0,0,0],[50,20,10]]}},{"id":"X05b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":8000,"bbox":[[0,0,0],[50,20,15]]}},{"id":"X06a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":785.4,"bbox":[[-10,0,0],[10,10,5]]}},{"id":"X06b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":785.4,"bbox":[[-10,0,0],[10,10,5]]}},{"id":"X06c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":1392.7,"bbox":[[-15,-5,0],[15,5,5]]}},{"id":"X07a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"X07b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"X08a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5980.69,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"X08b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5946.35,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"X09a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"bbox":[[null,null,0],[null,null,5]]}},{"id":"X10a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10f","scripted":false,"why_not":"Measured on Solid Edge 2026 (z87): the helix protrusion call (Models.AddFiniteBaseHelix) with a zero height still builds a helix pitch x turns tall, so it makes no flat spiral; with a taper angle or taper by ratio it adds no solid at all; and HelicalCurves.AddSpiralCurve (the flat spiral curve, all three of its methods) fails with an invalid index because a new part has no reference axis to give it (RefAxes.Count is 0)","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10g","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X11a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X11b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X12a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X12b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X12c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X13a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X13b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X14a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X14b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X15a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X15b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"E01a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"E01b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,-5],[10,15,5]]}},{"id":"E01c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":8400,"bbox":[[-10,-15,-4],[10,15,10]]}},{"id":"E01d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":7200,"bbox":[[-10,-15,0],[10,15,12]]}},{"id":"E01e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":9000,"bbox":[[-10,-15,-3],[10,15,12]]}},{"id":"E01f","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5572.76,"bbox":[[-10,-15,0],[10,15,10]],"hints":[{"volume":6447.65,"text":"The taper went outward, so the block widens as it rises. Use \u22125\u00b0 (or flip the taper) so it narrows."}]}},{"id":"E02a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":9015.93,"bbox":[[-10,-15,0],[10,15,15]],"hints":[{"volume":7005.31,"text":"The cylinder joined the block. For a, the operation is New Solid, so it stays a second body."}]}},{"id":"E02b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":7005.31,"bbox":[[-10,-15,0],[10,15,15]]}},{"id":"E02c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":3989.38,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"E02d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":2010.62,"bbox":[[-8,-8,0],[8,8,10]]}},{"id":"E02e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":3989.38,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"E03a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":60000,"bbox":[[0,0,0],[100,60,10]],"hints":[{"volume":18000,"text":"Only the x 0\u202630 side is left. For a, the method is Split Solid, so both bodies stay."},{"volume":42000,"text":"Only the x 30\u2026100 side is left. For a, the method is Split Solid, so both bodies stay."}]}},{"id":"E03b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":18000,"bbox":[[0,0,0],[30,60,10]],"hints":[{"volume":42000,"text":"The wrong side was removed: b keeps x 0\u202630 and removes the +X side."}]}},{"id":"E03c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":42000,"bbox":[[30,0,0],[100,60,10]],"hints":[{"volume":18000,"text":"The wrong side was removed: c keeps x 30\u2026100 and removes the \u2212X side."}]}},{"id":"E03d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":60000,"bbox":[[0,0,0],[100,60,10]],"manual":"Splitting with a surface gives the same bodies as the work plane, so we check the method in the file by hand."}},{"id":"E03e","scripted":false,"why_not":"Built and measured on Solid Edge 2026 (z87): Splits.Add with the extruded surface as tool (its construction body) splits the block into the same two bodies as the plane tool of E03a (volume 60000, bounds 0 to 100, 12 faces, same vertices), so the recipe check that this twin must differ from E03a cannot pass","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":60000,"manual":"Splitting with a surface gives the same two solids as the work plane (the surface is removed afterwards), so it looks the same as E03a and we check the method in the file by hand."}},{"id":"F01a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"F01b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":7200,"bbox":[[-10,-15,0],[10,15,12]]}},{"id":"F04a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5803.65,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"F04b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5671.7,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"F04c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5882.19,"bbox":[[-10,-15,0],[10,15,10]],"hints":[{"volume":5803.65,"text":"The hole goes all the way through. Set Extents to Distance, depth 6."}]}},{"id":"F04d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5803.65,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"F04e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5872.36,"bbox":[[-10,-15,0],[10,15,10]],"hints":[{"volume":5901.85,"text":"The 6 mm reached the drill tip rather than where the tip starts. Note on the card how Fusion measured it; we check this one by hand."},{"volume":5882.19,"text":"The hole has a flat bottom. Set Drill Point to Angle, 118\u00b0."}]}},{"id":"F10a","scripted":false,"why_not":"Solid Edge mapping not implemented for joint; preserve requested application semantics","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"F10b","scripted":false,"why_not":"Solid Edge mapping not implemented for joint; preserve requested application semantics","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"F10c","scripted":false,"why_not":"Solid Edge mapping not implemented for joint; preserve requested application semantics","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"F10d","scripted":false,"why_not":"Solid Edge mapping not implemented for joint; preserve requested application semantics","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"F10e","scripted":false,"why_not":"Solid Edge mapping not implemented for joint; preserve requested application semantics","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"F10f","scripted":false,"why_not":"Solid Edge mapping not implemented for joint; preserve requested application semantics","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"F10g","scripted":false,"why_not":"Solid Edge mapping not implemented for joint; preserve requested application semantics","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"F10h","scripted":false,"why_not":"Solid Edge mapping not implemented for joint; preserve requested application semantics","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"D01a","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F01a","stem":"F01a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"F01a.par","parts":[{"id":"F01a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F01a","views":[{"type":"base","orientation":"Front","scale":"1:1"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D01b","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F01a","stem":"F01a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"F01a.par","parts":[{"id":"F01a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F01a","views":[{"type":"base","orientation":"Front","scale":"1:1"},{"type":"projected","orientation":"Top"},{"type":"projected","orientation":"Right"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D01c","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F01a","stem":"F01a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"F01a.par","parts":[{"id":"F01a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F01a","views":[{"type":"base","orientation":"Front","scale":"1:1"},{"type":"projected","orientation":"isometric"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D01d","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F01a","stem":"F01a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"F01a.par","parts":[{"id":"F01a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A3","orientation":"portrait_if_available","model":"F01a","views":[{"type":"base","orientation":"Front","scale":"1:1"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D01e","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F01a","stem":"F01a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"F01a.par","parts":[{"id":"F01a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F01a","views":[{"type":"base","orientation":"Front","scale":"1:1"},{"type":"detail","center":"base_top_right_corner","diameter":5,"scale":"2:1"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D01f","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F01a","stem":"F01a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"F01a.par","parts":[{"id":"F01a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F01a","views":[{"type":"base","orientation":"Front","scale":"1:1"}],"dimensions":[{"type":"linear","value":20,"axis":"width"},{"type":"linear","value":10,"axis":"height"}],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D01g","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F01a","stem":"F01a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"F01a.par","parts":[{"id":"F01a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F01a","views":[{"type":"base","orientation":"Front","scale":"1:1"}],"dimensions":[],"note":{"text":"TEST NOTE","leader":"base_top_edge"},"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D01h","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F01a","stem":"F01a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"F01a.par","parts":[{"id":"F01a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F01a","views":[{"type":"base","orientation":"Front","scale":"1:1"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":{"title":"D01H","part_number":"P-001","designer":"VOL"},"export":null,"edit":null,"update":false}},{"id":"D02a","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F01a","stem":"F01a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"F01a.par","parts":[{"id":"F01a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F01a","views":[{"type":"base","orientation":"Front","scale":"1:1"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]},{"number":2,"size":"A4","orientation":"landscape","model":"F01a","views":[{"type":"base","model":"F01a","orientation":"Top","scale":"1:1"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D03a","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F04a","stem":"F04a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"},{"type":"hole","at":[0,0,10],"on_face":{"face":{"contains":[0,0,10],"normal":"+Z"}},"hole_type":"simple","dia":5,"through_all":true}],"file":"F04a.par","parts":[{"id":"F04a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"},{"type":"hole","at":[0,0,10],"on_face":{"face":{"contains":[0,0,10],"normal":"+Z"}},"hole_type":"simple","dia":5,"through_all":true}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F04a","views":[{"type":"base","orientation":"Front","scale":"1:1"},{"type":"section","label":"A-A","line":{"x":0,"direction":"vertical"},"placement":"beside"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D03b","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F04a","stem":"F04a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"},{"type":"hole","at":[0,0,10],"on_face":{"face":{"contains":[0,0,10],"normal":"+Z"}},"hole_type":"simple","dia":5,"through_all":true}],"file":"F04a.par","parts":[{"id":"F04a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"},{"type":"hole","at":[0,0,10],"on_face":{"face":{"contains":[0,0,10],"normal":"+Z"}},"hole_type":"simple","dia":5,"through_all":true}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F04a","views":[{"type":"base","orientation":"Front","scale":"1:1"},{"type":"section","label":"A-A","line":{"x":0,"direction":"vertical"},"placement":"beside"}],"dimensions":[{"view":"A-A","type":"linear","value":5,"across":"hole"}],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D03c","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F04a","stem":"F04a","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"},{"type":"hole","at":[0,0,10],"on_face":{"face":{"contains":[0,0,10],"normal":"+Z"}},"hole_type":"simple","dia":5,"through_all":true}],"file":"F04a.par","parts":[{"id":"F04a","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"},{"type":"hole","at":[0,0,10],"on_face":{"face":{"contains":[0,0,10],"normal":"+Z"}},"hole_type":"simple","dia":5,"through_all":true}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F04a","views":[{"type":"base","orientation":"Front","scale":"1:1"},{"type":"section","label":"A-A","line":{"x":0,"direction":"vertical"},"placement":"beside"}],"dimensions":[{"view":"A-A","type":"linear","value":5,"across":"hole"}],"note":null,"parts_list":null,"balloons":[],"centerlines":[{"view":"A-A","axis":"hole"}]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D04a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":9608.63,"bbox":[[0,0,0],[40,30,30]]}},{"id":"D05a","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"D04a","stem":"D04a","kind":"part","ops":[{"type":"sketch","plane":"XZ","entities":[{"type":"line","a":[0,0,0],"b":[40,0,0]},{"type":"line","a":[40,0,0],"b":[40,0,5]},{"type":"line","a":[40,0,5],"b":[5,0,5]},{"type":"line","a":[5,0,5],"b":[5,0,30]},{"type":"line","a":[5,0,30],"b":[0,0,30]},{"type":"line","a":[0,0,30],"b":[0,0,0]}],"dims":true},{"type":"extrude","profile":"last","distance":30,"direction":"+","op":"new","extent":"distance","axis":"Y"},{"type":"hole","at":[25,15,5],"on_face":{"face":{"contains":[25,15,5],"normal":"+Z"}},"hole_type":"simple","dia":6,"through_all":true}],"file":"D04a.par","parts":[{"id":"D04a","ops":[{"type":"sketch","plane":"XZ","entities":[{"type":"line","a":[0,0,0],"b":[40,0,0]},{"type":"line","a":[40,0,0],"b":[40,0,5]},{"type":"line","a":[40,0,5],"b":[5,0,5]},{"type":"line","a":[5,0,5],"b":[5,0,30]},{"type":"line","a":[5,0,30],"b":[0,0,30]},{"type":"line","a":[0,0,30],"b":[0,0,0]}],"dims":true},{"type":"extrude","profile":"last","distance":30,"direction":"+","op":"new","extent":"distance","axis":"Y"},{"type":"hole","at":[25,15,5],"on_face":{"face":{"contains":[25,15,5],"normal":"+Z"}},"hole_type":"simple","dia":6,"through_all":true}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"D04a","views":[{"type":"base","orientation":"show_L","scale":"1:1"},{"type":"projected","direction":"vertical"},{"type":"projected","direction":"beside"}],"dimensions":[{"type":"linear","value":40,"between":[[0,0,0],[40,0,0]]},{"type":"linear","value":30,"between":[[0,0,0],[0,0,30]]},{"type":"linear","value":5,"between":[[40,0,0],[40,0,5]]},{"type":"linear","value":25,"between":[[0,15,5],[25,15,5]]}],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":{"format":"DXF","version":[2018,2000],"scale":"1:1","text":"not_exploded"},"edit":null,"update":false}},{"id":"D06a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":21214.6,"bbox":[[0,0,0],[60,40,10]]}},{"id":"D07a","scripted":false,"why_not":"The radius dimension: Dimensions.AddRadius and Dimensions.AddRadialDiameter on the view circle both raise the TabletPC inking error (Solid Edge 2026 raised \"TabletPC inking error code. Initialization failure\" (HRESULT 0x80040223) on the test machine, also after Activate on the document and the sheet, and also with the Solid Edge window visible: re-measured on z87 on 2026-11-23 hidden and visible, same error); Dimensions.AddCircularDiameter works but reads the diameter (10 mm), not the radius 5 the recipe asks for, and AddDistanceBetweenObjects from the centre is a linear dimension, not a radius","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{}},{"id":"D08a","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F10a","stem":"F10a","kind":"assembly","ops":[{"type":"assembly","component":{"name":"block","grounded":true,"ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}},{"type":"assembly","component":{"name":"pin","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"circle","c":[0,0,0],"r":2.5}],"dims":true},{"type":"extrude","profile":"last","distance":20,"direction":"+","op":"new","extent":"distance"}]}},{"type":"app_specific","app":"fusion","op":"joint","params":{"type":"rigid","a":{"component":"pin","at":[0,0,0]},"b":{"component":"block","at":[0,0,10]},"axis":"Z"}}],"file":"F10a.asm","parts":[{"id":"F10a-block","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]},{"id":"F10a-pin","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"circle","c":[0,0,0],"r":2.5}],"dims":true},{"type":"extrude","profile":"last","distance":20,"direction":"+","op":"new","extent":"distance"}]}],"components":[{"name":"block","file":"F10a-block.par","at":[0,0,0],"grounded":true},{"name":"pin","file":"F10a-pin.par","at":[0,0,10],"grounded":false}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F10a","views":[{"type":"base","orientation":"Front","scale":"1:1"}],"dimensions":[],"note":null,"parts_list":{"placement":"top_right"},"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D08b","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"F10a","stem":"F10a","kind":"assembly","ops":[{"type":"assembly","component":{"name":"block","grounded":true,"ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}},{"type":"assembly","component":{"name":"pin","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"circle","c":[0,0,0],"r":2.5}],"dims":true},{"type":"extrude","profile":"last","distance":20,"direction":"+","op":"new","extent":"distance"}]}},{"type":"app_specific","app":"fusion","op":"joint","params":{"type":"rigid","a":{"component":"pin","at":[0,0,0]},"b":{"component":"block","at":[0,0,10]},"axis":"Z"}}],"file":"F10a.asm","parts":[{"id":"F10a-block","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]},{"id":"F10a-pin","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"circle","c":[0,0,0],"r":2.5}],"dims":true},{"type":"extrude","profile":"last","distance":20,"direction":"+","op":"new","extent":"distance"}]}],"components":[{"name":"block","file":"F10a-block.par","at":[0,0,0],"grounded":true},{"name":"pin","file":"F10a-pin.par","at":[0,0,10],"grounded":false}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"F10a","views":[{"type":"base","orientation":"Front","scale":"1:1"}],"dimensions":[],"note":null,"parts_list":{"placement":"top_right"},"balloons":["block","pin"],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D09a","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"D09-part","stem":"D09a-D09-part","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"D09a-D09-part.par","parts":[{"id":"D09a-D09-part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"D09-part","views":[{"type":"base","orientation":"Front","scale":"1:1"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":null,"update":false}},{"id":"D09b","scripted":true,"why_not":"","progid":"SolidEdge.DraftDocument","suffix":".dft","expect":{},"draft":{"models":[{"name":"D09-part","stem":"D09b-D09-part","kind":"part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}],"file":"D09b-D09-part.par","parts":[{"id":"D09b-D09-part","ops":[{"type":"sketch","plane":"XY","entities":[{"type":"rect_center","c":[0,0,0],"w":20,"h":30}],"dims":true},{"type":"extrude","profile":"last","distance":10,"direction":"+","op":"new","extent":"distance"}]}]}],"sheets":[{"number":1,"size":"A4","orientation":"landscape","model":"D09-part","views":[{"type":"base","orientation":"Front","scale":"1:1"}],"dimensions":[],"note":null,"parts_list":null,"balloons":[],"centerlines":[]}],"title_block":"default","export":null,"edit":{"name":"D09-part","feature":"extrude","distance":12},"update":true}}]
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
