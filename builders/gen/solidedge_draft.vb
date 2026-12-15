    ' ---- Drawings (Draft documents). Everything below is read by the emitter from solidedge_draft.vb. Lengths are meters in the API.
    Private draftDims As New List(Of Object)()

    Private Function DNum(ByVal v As Object) As Double
        Return Convert.ToDouble(v, Globalization.CultureInfo.InvariantCulture)
    End Function
    Private Function DDict(ByVal v As Object) As Dictionary(Of String, Object)
        Return CType(v, Dictionary(Of String, Object))
    End Function
    Private Function DList(ByVal v As Object) As Object()
        If v Is Nothing Then Return New Object() {}
        Return CType(v, Object())
    End Function
    Private Function DHas(ByVal d As Dictionary(Of String, Object), ByVal key As String) As Boolean
        Return d.ContainsKey(key) AndAlso d(key) IsNot Nothing
    End Function
    Private Function DScale(ByVal text As Object) As Double
        If text Is Nothing Then Return 1.0
        Dim p As String() = CStr(text).Split(":"c)
        Return DNum(p(0)) / DNum(p(1))
    End Function
    Private Function DSheetCode(ByVal size As String, ByVal orientation As String) As Integer
        Dim tall As Boolean = orientation.StartsWith("portrait")
        If size = "A4" Then Return If(tall, 28, 29)
        If size = "A3" Then Return If(tall, 30, 31)
        If size = "Letter" Then Return If(tall, 12, 13)
        Throw New Exception("Sheet size " & size & " is not mapped")
    End Function
    Private Sub DBuildPart(ByVal app As Object, ByVal partId As String)
        Dim target As String = Path.Combine(RunFolder, partId & ".par")
        If File.Exists(target) Then Return
        Dim doc As Object = Nothing
        Try
            stepName = "draft model " & partId
            currentRecipe = partId
            doc = NewDocument(app, "SolidEdge.PartDocument")
            doc.ModelingMode = 2
            InitializeInterop(app)
            BuildDesign(doc, partId)
            BlankProperties(doc)
            doc.SaveAs(target)
            ' The STEP copy is the reference a reader's result is compared with, as for every other recipe.
            stepName = "draft model STEP " & partId
            BlankProperties(doc)
            doc.SaveAs(Path.ChangeExtension(target, ".step"))
        Finally
            currentRecipe = ""
            If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
        End Try
    End Sub
    Private Sub DBuildModel(ByVal app As Object, ByVal model As Dictionary(Of String, Object))
        For Each part As Object In DList(model("parts"))
            DBuildPart(app, CStr(DDict(part)("id")))
        Next
        If CStr(model("kind")) <> "assembly" Then Return
        Dim target As String = Path.Combine(RunFolder, CStr(model("file")))
        If File.Exists(target) Then Return
        Dim doc As Object = Nothing
        Try
            stepName = "draft assembly " & CStr(model("name"))
            doc = NewDocument(app, "SolidEdge.AssemblyDocument")
            BlankProperties(doc)
            doc.SaveAs(target)
            For Each c As Object In DList(model("components"))
                Dim comp As Dictionary(Of String, Object) = DDict(c)
                Dim occ As Object = doc.Occurrences.AddByFilename(Dependency(Path.GetFileNameWithoutExtension(CStr(comp("file")))))
                ClearInitialRelations(occ)
                Dim at As Object() = DList(comp("at"))
                occ.PutTransform(DNum(at(0)) / 1000, DNum(at(1)) / 1000, DNum(at(2)) / 1000, 0, 0, 0)
                If CBool(comp("grounded")) Then doc.Relations3d.AddGround(occ)
            Next
            BlankProperties(doc)
            doc.SaveAs(target)
            stepName = "draft assembly STEP " & CStr(model("name"))
            BlankProperties(doc)
            doc.SaveAs(Path.ChangeExtension(target, ".step"))
        Finally
            If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
        End Try
    End Sub
    Private Function DLines(ByVal view As Object) As List(Of Double())
        ' straight edges of a view: x1,y1,x2,y2 in meters in the view's own sheet frame
        Dim result As New List(Of Double())()
        Dim lines As Object = view.DVLines2d
        For i As Integer = 1 To CInt(lines.Count)
            Dim x1, y1, x2, y2 As Double
            lines.Item(i).GetStartPoint(x1, y1)
            lines.Item(i).GetEndPoint(x2, y2)
            result.Add(New Double() {x1, y1, x2, y2})
        Next
        Return result
    End Function
    Private Function DLineIndex(ByVal view As Object, ByVal horizontal As Boolean, ByVal length As Double, ByVal pick As String) As Integer
        ' index (1 based) of the horizontal or vertical edge of the wanted length; pick = min/max of the cross coordinate
        Dim best As Integer = 0, bestCross As Double = 0
        Dim all As List(Of Double()) = DLines(view)
        For i As Integer = 0 To all.Count - 1
            Dim l As Double() = all(i)
            Dim len As Double = Math.Sqrt((l(2) - l(0)) ^ 2 + (l(3) - l(1)) ^ 2)
            Dim isH As Boolean = Math.Abs(l(3) - l(1)) < 0.0000001
            Dim isV As Boolean = Math.Abs(l(2) - l(0)) < 0.0000001
            If Math.Abs(len - length) > 0.00001 Then Continue For
            If horizontal AndAlso Not isH Then Continue For
            If Not horizontal AndAlso Not isV Then Continue For
            Dim cross As Double = If(horizontal, l(1), l(0))
            If best = 0 OrElse (pick = "min" AndAlso cross < bestCross) OrElse (pick = "max" AndAlso cross > bestCross) Then
                best = i + 1
                bestCross = cross
            End If
        Next
        If best = 0 Then Throw New Exception("no " & If(horizontal, "horizontal", "vertical") & " edge of length " & CStr(Math.Round(length * 1000, 3)) & " mm in the view")
        Return best
    End Function
    Private Function DDump(ByVal view As Object) As String
        Dim parts As New List(Of String)()
        For Each l As Double() In DLines(view)
            parts.Add("(" & CStr(Math.Round(l(0) * 1000, 2)) & "," & CStr(Math.Round(l(1) * 1000, 2)) & ")-(" & CStr(Math.Round(l(2) * 1000, 2)) & "," & CStr(Math.Round(l(3) * 1000, 2)) & ")")
        Next
        Dim circles As Object = view.DVCircles2d
        For i As Integer = 1 To CInt(circles.Count)
            Dim cx, cy As Double
            circles.Item(i).GetCenterPoint(cx, cy)
            parts.Add("circle@" & CStr(Math.Round(cx * 1000, 2)) & "," & CStr(Math.Round(cy * 1000, 2)))
        Next
        Return String.Join(" ", parts.ToArray())
    End Function
    Private Function DDimValue(ByVal d As Object) As Double
        Return CDbl(d.Value)
    End Function
    ' Measured on Solid Edge 2026: a dimension or balloon given a view's own DVLine2d / DVCircle2d is drawn at the view's 2D
    ' coordinates taken as sheet coordinates, near the sheet's lower left corner and mostly off the page (its value still reads
    ' right). Given the object's Reference and points mapped with ViewToSheet, it is drawn on the view. Every dimension and
    ' balloon on a drawing view goes through these two.
    Private Function DRef(ByVal o As Object) As Object
        Return o.Reference
    End Function
    Private Function DOnSheet(ByVal view As Object, ByVal x As Double, ByVal y As Double) As Double()
        Dim sx, sy As Double
        view.ViewToSheet(x, y, sx, sy)
        Return New Double() {sx, sy}
    End Function
    ' Measured on Solid Edge 2026: SheetSizeOption leaves the template's background (the ISO Metric draft's A2 border and title
    ' block) on the sheet, so on an A4 sheet the border ran off the page. The background sheet of the same size goes on; when the
    ' template has none (ISO Metric has no portrait or Letter background) the sheet shows no background. Returns its name or "".
    Private Function DMatchBackground(ByVal dft As Object, ByVal sh As Object) As String
        Dim code As Integer = CInt(sh.SheetSetup.SheetSizeOption)
        For Each bs As Object In dft.Sections.BackgroundSection.Sheets
            If CInt(bs.SheetSetup.SheetSizeOption) = code Then
                ' Measured: Background cannot be set late-bound (put or putref: member not found) and ReplaceBackground with the
                ' template file fails (E_FAIL); the interop Sheet interface's own property sets it, and it holds after a reopen.
                ApiType("Sheet").GetProperty("Background").SetValue(sh, bs, Nothing)
                sh.BackgroundVisible = True
                ' The title block prints the document's dates (ISO Metric: %{Origination Date/@MM/dd/yy} under DATE); fixtures carry
                ' no dates, so a date field on this drawing's own copy of the background is emptied (the template is not touched;
                ' an emptied field reads back as null, so the text is read with Convert.ToString).
                For Each field As Object In bs.Balloons
                    If System.Text.RegularExpressions.Regex.IsMatch(Convert.ToString(field.BalloonText), "(?i)%\{[^}]*date") Then field.BalloonText = ""
                Next
                Return CStr(bs.Name)
            End If
        Next
        sh.BackgroundVisible = False
        Return ""
    End Function
    ' The sheet extent of a drawing object (view, dimension, balloon) in metres: x0, y0, x1, y1.
    Private Function DRange(ByVal o As Object) As Double()
        Dim x0, y0, x1, y1 As Double
        o.Range(x0, y0, x1, y1)
        Return New Double() {x0, y0, x1, y1}
    End Function
    Private Function DViewsFit(ByVal views As List(Of Object), ByVal w As Double, ByVal h As Double) As Boolean
        If views.Count = 0 Then Return True
        Dim u As Double() = DRange(views(0))
        For Each vw As Object In views
            Dim r As Double() = DRange(vw)
            u = New Double() {Math.Min(u(0), r(0)), Math.Min(u(1), r(1)), Math.Max(u(2), r(2)), Math.Max(u(3), r(3))}
        Next
        Return u(2) - u(0) <= w - 0.024 AndAlso u(3) - u(1) <= h - 0.024
    End Function
    Private Sub DMoveView(ByVal vw As Object, ByVal dx As Double, ByVal dy As Double)
        Dim ox, oy As Double
        vw.GetOrigin(ox, oy)
        vw.SetOrigin(ox + dx, oy + dy)
    End Sub
    Private Function DOverlap(ByVal a As Double(), ByVal b As Double(), ByVal g As Double) As Boolean
        Return a(0) < b(2) + g AndAlso b(0) < a(2) + g AndAlso a(1) < b(3) + g AndAlso b(1) < a(3) + g
    End Function
    Private Function DMm(ByVal r As Double()) As String
        Return CStr(Math.Round(r(0) * 1000, 1)) & "," & CStr(Math.Round(r(1) * 1000, 1)) & ".." & CStr(Math.Round(r(2) * 1000, 1)) & "," & CStr(Math.Round(r(3) * 1000, 1))
    End Function
    ' The title block and the revision table of the sheet's background, as two boxes (sheet metres). Measured on Solid Edge 2026
    ' (ISO Metric template): both are plain lines on the background sheet (A4: title block 144..287 x 10..61 mm, revision table
    ' 160..287 x 181..200 mm; A3 to A1 the same shape); the frame lines run nearly the whole sheet and are left out. The lines are
    ' split at the sheet's half height into the lower box and the upper box. No background (portrait, Letter): no boxes.
    Private Function DBlocks(ByVal sh As Object, ByVal w As Double, ByVal h As Double) As List(Of Double())
        Dim boxes As New List(Of Double())()
        Try
            If Not CBool(sh.BackgroundVisible) OrElse sh.Background Is Nothing Then Return boxes
            Dim lo As Double() = Nothing, hi As Double() = Nothing
            Dim ls As Object = sh.Background.Lines2d
            For i As Integer = 1 To CInt(ls.Count)
                Dim x1, y1, x2, y2 As Double
                ls.Item(i).GetStartPoint(x1, y1)
                ls.Item(i).GetEndPoint(x2, y2)
                If Math.Abs(x2 - x1) > 0.9 * w OrElse Math.Abs(y2 - y1) > 0.9 * h Then Continue For
                Dim r As Double() = New Double() {Math.Min(x1, x2), Math.Min(y1, y2), Math.Max(x1, x2), Math.Max(y1, y2)}
                If (y1 + y2) / 2 > h / 2 Then
                    hi = If(hi Is Nothing, r, New Double() {Math.Min(hi(0), r(0)), Math.Min(hi(1), r(1)), Math.Max(hi(2), r(2)), Math.Max(hi(3), r(3))})
                Else
                    lo = If(lo Is Nothing, r, New Double() {Math.Min(lo(0), r(0)), Math.Min(lo(1), r(1)), Math.Max(lo(2), r(2)), Math.Max(lo(3), r(3))})
                End If
            Next
            If lo IsNot Nothing Then boxes.Add(lo)
            If hi IsNot Nothing Then boxes.Add(hi)
        Catch
        End Try
        Return boxes
    End Function
    ' "" when every view lies inside the sheet less the margin, no two views overlap and no view lies over the title block or
    ' the revision table; else what is wrong.
    Private Function DLayoutProblem(ByVal views As List(Of Object), ByVal types As List(Of String), ByVal blocks As List(Of Double()), ByVal w As Double, ByVal h As Double) As String
        Const margin As Double = 0.012
        For k As Integer = 0 To views.Count - 1
            Dim r As Double() = DRange(views(k))
            If r(0) < margin - 0.000001 OrElse r(1) < margin - 0.000001 OrElse r(2) > w - margin + 0.000001 OrElse r(3) > h - margin + 0.000001 Then Return "the " & types(k) & " view (" & DMm(r) & " mm) is not inside the sheet"
            For Each bk As Double() In blocks
                If DOverlap(r, bk, 0) Then Return "the " & types(k) & " view (" & DMm(r) & " mm) lies over the title block or revision table (" & DMm(bk) & " mm)"
            Next
            For j As Integer = 0 To k - 1
                If DOverlap(r, DRange(views(j)), 0) Then Return "the " & types(k) & " view (" & DMm(r) & " mm) overlaps the " & types(j) & " view (" & DMm(DRange(views(j))) & " mm)"
            Next
        Next
        Return ""
    End Function
    ' The first place, top down and left to right in 2 mm steps, for a box of w x h (metres) inside the sheet less the margin and 8 mm
    ' clear of every taken box: {left, top}, or Nothing.
    Private Function DFindSpot(ByVal bw As Double, ByVal bh As Double, ByVal taken As List(Of Double()), ByVal w As Double, ByVal h As Double) As Double()
        Const margin As Double = 0.012, gap As Double = 0.008, stepM As Double = 0.002
        Dim top As Double = h - margin
        While top - bh >= margin - 0.000001
            Dim x As Double = margin
            While x + bw <= w - margin + 0.000001
                Dim cand As Double() = New Double() {x, top - bh, x + bw, top}
                Dim free As Boolean = True
                For Each t As Double() In taken
                    If DOverlap(cand, t, gap) Then
                        free = False
                        Exit For
                    End If
                Next
                If free Then Return New Double() {x, top}
                x += stepM
            End While
            top -= stepM
        End While
        Return Nothing
    End Function
    ' When the views do not fit the sheet, overlap, or lie over the title block (D15a, D16a on A4: the section view was made over the
    ' side view, the isometric view sat at three quarters of the width), they are laid out again. The base view and the views folded
    ' from it stay where they are when they fit (moving the base view leaves a section's cutting line behind: D15a's cut then missed
    ' the part); otherwise that group moves to the top left. Every other view (isometric, section, detail, a rescaled side view) is
    ' freed from its alignment (DrawingViews.Unalign, as for D07a) and put at the first place, top down and left to right in 2 mm
    ' steps, that is inside the sheet and 8 mm clear of the other views and of the title block and revision table. A layout that is
    ' still wrong fails the run.
    Private Sub DPackViews(ByVal app As Object, ByVal sh As Object, ByVal views As List(Of Object), ByVal types As List(Of String), ByVal w As Double, ByVal h As Double, ByVal blocks As List(Of Double()), ByVal notes As List(Of String))
        Const gap As Double = 0.008
        Dim baseIdx As Integer = Math.Max(0, types.IndexOf("base"))
        For k As Integer = 0 To views.Count - 1
            If types(k) = "section" OrElse types(k) = "detail" Then
                Try
                    app.ActiveSelectSet.RemoveAll()
                    app.ActiveSelectSet.Add(views(k))
                    sh.DrawingViews.Unalign()
                    app.ActiveSelectSet.RemoveAll()
                Catch ex As Exception
                    notes.Add("pack: " & types(k) & " view not unaligned: " & ex.Message)
                End Try
            End If
        Next
        ' which views move with the base view, and along which axis (a 1 mm test move, then back). Measured on Solid Edge 2026 (
        ' D15a): a view folded above or below the base view follows it sideways only, one folded beside it up and down only.
        Dim before As New List(Of Double())()
        For Each vw As Object In views
            before.Add(DRange(vw))
        Next
        DMoveView(views(baseIdx), 0.001, 0.001)
        Dim group As New List(Of Integer)(), followX As New List(Of Boolean)(), followY As New List(Of Boolean)()
        For k As Integer = 0 To views.Count - 1
            Dim r As Double() = DRange(views(k))
            Dim fx As Boolean = Math.Abs(r(0) - before(k)(0) - 0.001) < 0.0000001, fy As Boolean = Math.Abs(r(1) - before(k)(1) - 0.001) < 0.0000001
            followX.Add(fx OrElse k = baseIdx)
            followY.Add(fy OrElse k = baseIdx)
            If fx OrElse fy OrElse k = baseIdx Then group.Add(k)
        Next
        DMoveView(views(baseIdx), -0.001, -0.001)
        Dim groupViews As New List(Of Object)(), groupTypes As New List(Of String)()
        For Each k As Integer In group
            groupViews.Add(views(k))
            groupTypes.Add(types(k))
        Next
        Dim groupProblem As String = DLayoutProblem(groupViews, groupTypes, blocks, w, h)
        If groupProblem <> "" Then
            ' close each folded view up to the base view, 8 mm apart, along the axis it is free to move on, then move the group to
            ' the top left: the base view moves both ways, each folded view takes the move its alignment did not give it
            Dim b0 As Double() = DRange(views(baseIdx))
            For Each k As Integer In group
                If k = baseIdx Then Continue For
                Dim r As Double() = DRange(views(k))
                If followX(k) AndAlso Not followY(k) Then
                    If r(1) >= b0(3) Then DMoveView(views(k), 0, b0(3) + gap - r(1)) Else DMoveView(views(k), 0, b0(1) - gap - r(3))
                ElseIf followY(k) AndAlso Not followX(k) Then
                    If r(0) >= b0(2) Then DMoveView(views(k), b0(2) + gap - r(0), 0) Else DMoveView(views(k), b0(0) - gap - r(2), 0)
                End If
            Next
            Dim g As Double() = DRange(views(group(0)))
            For Each k As Integer In group
                Dim r As Double() = DRange(views(k))
                g = New Double() {Math.Min(g(0), r(0)), Math.Min(g(1), r(1)), Math.Max(g(2), r(2)), Math.Max(g(3), r(3))}
            Next
            Dim spot As Double() = DFindSpot(g(2) - g(0), g(3) - g(1), blocks, w, h)
            If spot Is Nothing Then Throw New Exception("no room on the sheet for the base view and the views folded from it (" & CStr(Math.Round((g(2) - g(0)) * 1000)) & " x " & CStr(Math.Round((g(3) - g(1)) * 1000)) & " mm) clear of the title block")
            Dim gdx As Double = spot(0) - g(0), gdy As Double = spot(1) - g(3)
            DMoveView(views(baseIdx), gdx, gdy)
            For Each k As Integer In group
                If k = baseIdx Then Continue For
                DMoveView(views(k), If(followX(k), 0.0, gdx), If(followY(k), 0.0, gdy))
            Next
            notes.Add("pack: the base view group was moved to the top left (" & groupProblem & ")")
        End If
        Dim taken As New List(Of Double())(blocks)
        For Each k As Integer In group
            taken.Add(DRange(views(k)))
        Next
        For k As Integer = 0 To views.Count - 1
            If group.Contains(k) Then Continue For
            Dim r As Double() = DRange(views(k))
            Dim vw As Double = r(2) - r(0), vh As Double = r(3) - r(1)
            Dim spot As Double() = DFindSpot(vw, vh, taken, w, h)
            If spot IsNot Nothing Then
                DMoveView(views(k), spot(0) - r(0), spot(1) - r(3))
                taken.Add(DRange(views(k)))
            End If
            If spot Is Nothing Then Throw New Exception("no room on the sheet for the " & types(k) & " view (" & CStr(Math.Round(vw * 1000)) & " x " & CStr(Math.Round(vh * 1000)) & " mm) beside the others and clear of the title block")
        Next
        Dim lines As New List(Of String)()
        For k As Integer = 0 To views.Count - 1
            lines.Add(types(k) & If(group.Contains(k), "*", "") & " " & DMm(DRange(views(k))))
        Next
        notes.Add("views laid out again: " & CStr(group.Count) & " with the base view (*), " & CStr(views.Count - group.Count) & " placed clear of them; ranges mm: " & String.Join("; ", lines.ToArray()))
        Dim problem As String = DLayoutProblem(views, types, blocks, w, h)
        If problem <> "" Then Throw New Exception("the views still do not lie right after the layout: " & problem)
    End Sub
    ' Views placed from the recipe's layout can spill past the sheet (a first-angle side view goes left of the base view). When the
    ' views together fit inside the sheet less a margin, every view is moved by the same amount so they do; their arrangement is kept.
    Private Sub DFitViews(ByVal views As List(Of Object), ByVal w As Double, ByVal h As Double)
        If views.Count = 0 Then Return
        Const margin As Double = 0.012
        Dim u As Double() = DRange(views(0))
        For Each vw As Object In views
            Dim r As Double() = DRange(vw)
            u = New Double() {Math.Min(u(0), r(0)), Math.Min(u(1), r(1)), Math.Max(u(2), r(2)), Math.Max(u(3), r(3))}
        Next
        If u(2) - u(0) > w - 2 * margin OrElse u(3) - u(1) > h - 2 * margin Then Throw New Exception("the views take " & CStr(Math.Round((u(2) - u(0)) * 1000)) & " x " & CStr(Math.Round((u(3) - u(1)) * 1000)) & " mm, more than the sheet holds")
        Dim dx As Double = If(u(0) < margin, margin - u(0), If(u(2) > w - margin, w - margin - u(2), 0.0))
        Dim dy As Double = If(u(1) < margin, margin - u(1), If(u(3) > h - margin, h - margin - u(3), 0.0))
        If dx = 0.0 AndAlso dy = 0.0 Then Return
        ' Origins are read first: moving a view moves the views aligned with it, so each is set from where it was.
        Dim origins As New List(Of Double())()
        For Each vw As Object In views
            Dim ox, oy As Double
            vw.GetOrigin(ox, oy)
            origins.Add(New Double() {ox, oy})
        Next
        For k As Integer = 0 To views.Count - 1
            views(k).SetOrigin(origins(k)(0) + dx, origins(k)(1) + dy)
        Next
    End Sub
    Private Sub DMakeHoleCenterline(ByVal sh As Object, ByVal view As Object)
        ' The centerline of a hole seen in section: Centerlines.AddBetweenTwoParallelLines on the two wall edges (the two vertical edges closest to the view center line).
        Dim all As List(Of Double()) = DLines(view)
        Dim first As Integer = 0, second As Integer = 0
        For i As Integer = 0 To all.Count - 1
            If Math.Abs(all(i)(2) - all(i)(0)) < 0.0000001 AndAlso Math.Abs(all(i)(3) - all(i)(1)) > 0.0000001 Then
                If first = 0 OrElse Math.Abs(all(i)(0)) < Math.Abs(all(first - 1)(0)) - 0.0000001 Then
                    second = first
                    first = i + 1
                ElseIf second = 0 OrElse Math.Abs(all(i)(0)) < Math.Abs(all(second - 1)(0)) - 0.0000001 Then
                    second = i + 1
                End If
            End If
        Next
        If first = 0 OrElse second = 0 Then Throw New Exception("the section view shows no pair of hole wall edges for a centerline")
        ' Measured on Solid Edge 2026: AddBetweenTwoParallelLines, AddBetweenTwoLines, AddByStart(End) and CenterMarks all raise the TabletPC
        ' inking error and leave the document unsaveable; Add with two points saves and reads back. The line runs along the hole axis (the middle
        ' of the two walls), 2 mm past the walls at both ends, in sheet coordinates (the edge lists are relative to the view origin).
        Dim ox, oy As Double
        view.GetOrigin(ox, oy)
        Dim axisX As Double = (all(first - 1)(0) + all(second - 1)(0)) / 2
        Dim lowY As Double = Math.Min(Math.Min(all(first - 1)(1), all(first - 1)(3)), Math.Min(all(second - 1)(1), all(second - 1)(3)))
        Dim highY As Double = Math.Max(Math.Max(all(first - 1)(1), all(first - 1)(3)), Math.Max(all(second - 1)(1), all(second - 1)(3)))
        sh.CenterLines.Add(ox + axisX, oy + lowY - 0.002, 0, ox + axisX, oy + highY + 0.002, 0)
    End Sub
    Private Function DMakeDimension(ByVal sh As Object, ByVal views As List(Of Object), ByVal spec As Dictionary(Of String, Object), ByVal model As String) As Dictionary(Of String, Object)
        If DHas(spec, "text_position") AndAlso CStr(spec("text_position")) <> "default" Then Throw New Exception("Unmeasured dimension text placement: " & CStr(spec("text_position")))
        Dim kind As String = CStr(spec("type"))
        stepName = "dimension " & kind & If(DHas(spec, "across"), " across the hole", If(DHas(spec, "between"), " between points", ""))
        Dim want As Double = If(DHas(spec, "value"), DNum(spec("value")), 0.0)
        Dim view As Object = views(0)
        Dim d As Object = Nothing
        Dim record As New Dictionary(Of String, Object) From {{"type", kind}, {"want", want}}
        If DHas(spec, "view") AndAlso views.Count > 1 Then view = views(views.Count - 1)
        If DHas(spec, "across") Then
            ' distance between the two wall edges of the hole in the section view
            Dim verticals As New List(Of Integer)()
            Dim all As List(Of Double()) = DLines(view)
            For i As Integer = 0 To all.Count - 1
                If Math.Abs(all(i)(2) - all(i)(0)) < 0.0000001 AndAlso Math.Abs(Math.Abs(all(i)(3) - all(i)(1)) - 0.01) < 0.00001 AndAlso Math.Abs(all(i)(0)) < want / 1000 * 0.51 Then verticals.Add(i + 1)
            Next
            If verticals.Count < 2 Then Throw New Exception("the section view shows " & CStr(verticals.Count) & " hole wall edges, expected 2")
            Dim a As Object = view.DVLines2d.Item(verticals(0)), b As Object = view.DVLines2d.Item(verticals(1))
            ' Measured on Solid Edge 2026: with keyPoint False the call reads the whole 10 mm height of the walls, not the gap between them;
            ' with keyPoint True on the lower end point of each wall it reads the gap (5 mm).
            Dim xa, ya, xb, yb, xe, ye As Double
            a.GetStartPoint(xa, ya)
            a.GetEndPoint(xe, ye)
            If ye < ya Then
                xa = xe
                ya = ye
            End If
            b.GetStartPoint(xb, yb)
            b.GetEndPoint(xe, ye)
            If ye < yb Then
                xb = xe
                yb = ye
            End If
            Dim pa As Double() = DOnSheet(view, xa, ya), pb As Double() = DOnSheet(view, xb, yb)
            d = sh.Dimensions.AddDistanceBetweenObjects(DRef(a), pa(0), pa(1), 0, True, DRef(b), pb(0), pb(1), 0, True)
        ElseIf kind = "radius" Then
            For Each candidate As Object In views
                If CInt(candidate.DVCircles2d.Count) > 0 Then view = candidate
            Next
            Dim circles As Object = view.DVCircles2d
            If CInt(circles.Count) < 1 Then Throw New Exception("the view shows no circle for a radius dimension")
            ' SDK: Dimensions.AddDimension(DimInitData), with igDimTypeRadial (2).
            ' Use the generic initializer rather than AddRadius/AddRadialDiameter.
            Dim init As Object = sh.Dimensions.DimInitData
            init.ClearCreationData()
            init.SetType(2)
            init.SetNumberOfParents(1)
            init.SetParentByIndex(0, DRef(circles.Item(1)), False, False, False, False, 0.0, 0.0, 0.0)
            d = sh.Dimensions.AddDimension(init)
            If CInt(d.DimensionType) <> 2 Then Throw New Exception("the created dimension is not radial")
        ElseIf kind = "diameter" Then
            For Each candidate As Object In views
                If CInt(candidate.DVCircles2d.Count) > 0 Then view = candidate
            Next
            Dim circles As Object = view.DVCircles2d
            If CInt(circles.Count) < 1 Then Throw New Exception("the view shows no circle for a diameter dimension")
            ' Measured on Solid Edge 2026 (2026-12-07): Dimensions.AddCircularDiameter on the circle's Reference draws the
            ' diameter on the view and reads the circle's diameter (10 for a 10 mm circle); given the view's DVCircle2d itself it
            ' raises member-not-found.
            d = sh.Dimensions.AddCircularDiameter(DRef(circles.Item(1)))
        ElseIf kind = "angle" AndAlso DHas(spec, "edges") AndAlso DHas(spec, "value") Then
            d = DAngleBetweenEdges(sh, view, spec, want)
        ElseIf kind = "angle" Then
            Dim all As List(Of Double()) = DLines(view)
            Dim topIdx As Integer = 0, slopeIdx As Integer = 0
            For i As Integer = 0 To all.Count - 1
                Dim l As Double() = all(i)
                If Math.Abs(l(3) - l(1)) < 0.0000001 AndAlso (topIdx = 0 OrElse l(1) > all(topIdx - 1)(1)) Then topIdx = i + 1
                If Math.Abs(l(3) - l(1)) > 0.0000001 AndAlso Math.Abs(l(2) - l(0)) > 0.0000001 Then slopeIdx = i + 1
            Next
            If topIdx = 0 OrElse slopeIdx = 0 Then Throw New Exception("the view has no sloped edge or top edge for an angle")
            Dim t As Object = view.DVLines2d.Item(topIdx), s As Object = view.DVLines2d.Item(slopeIdx)
            ' Measured on Solid Edge 2026 (test machine, 2026-12-04): AddAngleBetweenObjects(top, sloped) reads 315, the outside of the
            ' corner, whichever end of each edge is picked (all four end pairs read 315, builder 2026.12.04.1 part 11): the
            ' dimension turns from the first object to the second. So the sloped edge goes first, which gives the inside
            ' (45, the recipe accepts it as the supplement of 135); each edge is picked at its end away from the corner.
            Dim tl As Double() = all(topIdx - 1), sl As Double() = all(slopeIdx - 1)
            Dim slope As Double = (sl(3) - sl(1)) / (sl(2) - sl(0))
            Dim cornerX As Double = sl(0) + (tl(1) - sl(1)) / slope, cornerY As Double = tl(1)
            Dim tp As Double() = If(Math.Abs(tl(0) - cornerX) > Math.Abs(tl(2) - cornerX), New Double() {tl(0), tl(1)}, New Double() {tl(2), tl(3)})
            Dim sp As Double() = If(Math.Abs(sl(1) - cornerY) > Math.Abs(sl(3) - cornerY), New Double() {sl(0), sl(1)}, New Double() {sl(2), sl(3)})
            Dim readings As New List(Of String)()
            Dim sps As Double() = DOnSheet(view, sp(0), sp(1)), tps As Double() = DOnSheet(view, tp(0), tp(1))
            For Each slopeFirst As Boolean In New Boolean() {True, False}
                If slopeFirst Then
                    d = sh.Dimensions.AddAngleBetweenObjects(DRef(s), sps(0), sps(1), 0, False, DRef(t), tps(0), tps(1), 0, False)
                Else
                    d = sh.Dimensions.AddAngleBetweenObjects(DRef(t), tps(0), tps(1), 0, False, DRef(s), sps(0), sps(1), 0, False)
                End If
                Dim deg As Double = DDimValue(d) * 180.0 / Math.PI
                readings.Add(If(slopeFirst, "sloped first ", "top first ") & CStr(Math.Round(deg, 2)))
                If deg <= 180.0 Then Exit For
                d.Delete()
                d = Nothing
            Next
            If d Is Nothing Then Throw New Exception("both orders of the top and sloped edges read the outside of the corner: " & String.Join(", ", readings.ToArray()))
        ElseIf kind = "aligned" Then
            Dim all As List(Of Double()) = DLines(view)
            Dim idx As Integer = 0
            For i As Integer = 0 To all.Count - 1
                Dim l As Double() = all(i)
                If Math.Abs(l(3) - l(1)) > 0.0000001 AndAlso Math.Abs(l(2) - l(0)) > 0.0000001 Then idx = i + 1
            Next
            If idx = 0 Then Throw New Exception("the view shows no sloped edge")
            d = sh.Dimensions.AddLength(DRef(view.DVLines2d.Item(idx)))
        ElseIf DHas(spec, "by_position") Then
            d = DByPosition(sh, views, spec, want)
        ElseIf DHas(spec, "between") Then
            Dim p As Object() = DList(spec("between"))
            Dim p0 As Object() = DList(p(0)), p1 As Object() = DList(p(1))
            Dim dx As Double = Math.Abs(DNum(p1(0)) - DNum(p0(0))), dy As Double = Math.Abs(DNum(p1(1)) - DNum(p0(1))), dz As Double = Math.Abs(DNum(p1(2)) - DNum(p0(2)))
            If model = "D04a" AndAlso Math.Abs(DNum(p0(1)) - 15) < 0.001 AndAlso Math.Abs(DNum(p1(1)) - 15) < 0.001 Then
                For Each candidate As Object In views
                    If CInt(candidate.DVCircles2d.Count) > 0 Then view = candidate
                Next
                ' hole center from the back face (x = 0): in the top view, the left edge to the circle center. Measured on Solid Edge 2026: keyPoint True on both
                ' objects reads the horizontal distance (25); keyPoint False on the edge reads 15 (the distance to the far edge).
                Dim circles As Object = view.DVCircles2d
                If CInt(circles.Count) < 1 Then Throw New Exception("the view shows no hole circle")
                Dim cx, cy As Double
                circles.Item(1).GetCenterPoint(cx, cy)
                Dim all As List(Of Double()) = DLines(view)
                Dim li As Integer = 0
                For i As Integer = 0 To all.Count - 1
                    If Math.Abs(all(i)(2) - all(i)(0)) < 0.0000001 AndAlso (li = 0 OrElse all(i)(0) < all(li - 1)(0)) Then li = i + 1
                Next
                Dim le As Object = view.DVLines2d.Item(li)
                Dim lx, ly As Double
                le.GetStartPoint(lx, ly)
                Dim pe As Double() = DOnSheet(view, lx, cy), pc As Double() = DOnSheet(view, cx, cy)
                d = sh.Dimensions.AddDistanceBetweenObjects(DRef(le), pe(0), pe(1), 0, True, DRef(circles.Item(1)), pc(0), pc(1), 0, True)
            Else
                ' an edge of the model: pick the horizontal / vertical edge of that length, in the view that shows it
                Dim horizontal As Boolean = (dx > dz)
                Dim length As Double = Math.Max(Math.Max(dx, dy), dz) / 1000
                Dim pickView As Object = view
                Dim index As Integer = 0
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
                    If index <> 0 Then Exit For
                Next
                If index = 0 Then Throw New Exception("no view shows an edge of " & CStr(Math.Max(Math.Max(dx, dy), dz)) & " mm")
                d = sh.Dimensions.AddLength(DRef(pickView.DVLines2d.Item(index)))
            End If
        Else
            ' linear: width (horizontal) or height (vertical) of the view; without an axis, the bottom horizontal edge of that length
            Dim horizontal As Boolean = (Not DHas(spec, "axis")) OrElse (CStr(spec("axis")) = "width")
            Dim index As Integer = DLineIndex(view, horizontal, want / 1000, "min")
            d = sh.Dimensions.AddLength(DRef(view.DVLines2d.Item(index)))
        End If
        Dim got As Double = DDimValue(d)
        If kind = "angle" Then
            record("got") = got * 180.0 / Math.PI
            record("unit") = "deg"
        Else
            record("got") = got * 1000
            record("unit") = "mm"
        End If
        Dim wantCmp As Double = want
        If kind = "angle" AndAlso DHas(spec, "edges") AndAlso DHas(spec, "value") Then
            ' two named edges: the recipe's angle, or its supplement (the other side of the corner)
            Dim g As Double = CDbl(record("got"))
            record("want") = want
            If Math.Abs(g - want) > 0.05 AndAlso Math.Abs(g - (180.0 - want)) > 0.05 Then Throw New Exception("angle dimension reads " & CStr(Math.Round(g, 4)) & " degrees, expected " & CStr(want))
        ElseIf kind = "angle" Then
            ' between the top edge and the sloped edge of the plate: 135 degrees inside the part (45 as the supplement)
            Dim g As Double = CDbl(record("got"))
            record("want") = 135.0
            If Math.Abs(g - 135.0) > 0.05 AndAlso Math.Abs(g - 45.0) > 0.05 Then Throw New Exception("angle dimension reads " & CStr(Math.Round(g, 4)) & " degrees, expected 135 (or 45)")
        Else
            If Math.Abs(CDbl(record("got")) - want) > 0.01 Then Throw New Exception(kind & " dimension reads " & CStr(Math.Round(CDbl(record("got")), 4)) & " mm, expected " & CStr(want) & "; view edges " & DDump(view))
        End If
        Return record
    End Function

    ' An angle between two edges the recipe names by their end points ((x, y) in the Top view, mm). Measured on Solid Edge 2026: a
    ' view's 2D coordinates are the model's own, centered on its bounding box; the Top view may turn the model, so each named edge
    ' is found by its length and its direction (along x or along y in the view, or sloped), and the two picked edges must share a
    ' corner, as the named ones do. AddAngleBetweenObjects turns from the first object to the second, so both orders are tried and
    ' the first that reads the recipe's angle (or its supplement) stays.
    Private Function DAngleBetweenEdges(ByVal sh As Object, ByVal view As Object, ByVal spec As Dictionary(Of String, Object), ByVal want As Double) As Object
        Dim edges As Object() = DList(spec("edges"))
        If edges.Length <> 2 Then Throw New Exception("an angle names " & CStr(edges.Length) & " edges, expected 2")
        Dim all As List(Of Double()) = DLines(view)
        Dim picks As New List(Of List(Of Integer))()
        For Each e As Object In edges
            Dim pts As Object() = DList(e)
            Dim a As Object() = DList(pts(0)), b As Object() = DList(pts(1))
            Dim len As Double = Math.Sqrt((DNum(b(0)) - DNum(a(0))) ^ 2 + (DNum(b(1)) - DNum(a(1))) ^ 2) / 1000
            Dim found As New List(Of Integer)()
            For i As Integer = 0 To all.Count - 1
                Dim l As Double() = all(i)
                If Math.Abs(Math.Sqrt((l(2) - l(0)) ^ 2 + (l(3) - l(1)) ^ 2) - len) < 0.00001 Then found.Add(i)
            Next
            If found.Count = 0 Then Throw New Exception("the view shows no edge of " & CStr(Math.Round(len * 1000, 3)) & " mm for the angle; view edges " & DDump(view))
            picks.Add(found)
        Next
        Dim near As Func(Of Double, Double, Double, Double, Boolean) = Function(x1, y1, x2, y2) Math.Abs(x1 - x2) < 0.000001 AndAlso Math.Abs(y1 - y2) < 0.000001
        Dim readings As New List(Of String)()
        For Each i As Integer In picks(0)
            For Each j As Integer In picks(1)
                If i = j Then Continue For
                Dim p As Double() = all(i), q As Double() = all(j)
                ' the shared corner, then each edge picked at its end away from it
                Dim cx As Double = Double.NaN, cy As Double = Double.NaN
                For Each pe As Double() In New Double()() {New Double() {p(0), p(1)}, New Double() {p(2), p(3)}}
                    For Each qe As Double() In New Double()() {New Double() {q(0), q(1)}, New Double() {q(2), q(3)}}
                        If near(pe(0), pe(1), qe(0), qe(1)) Then
                            cx = pe(0)
                            cy = pe(1)
                        End If
                    Next
                Next
                If Double.IsNaN(cx) Then Continue For
                Dim pf As Double() = If(near(p(0), p(1), cx, cy), New Double() {p(2), p(3)}, New Double() {p(0), p(1)})
                Dim qf As Double() = If(near(q(0), q(1), cx, cy), New Double() {q(2), q(3)}, New Double() {q(0), q(1)})
                Dim ps As Double() = DOnSheet(view, (pf(0) + cx) / 2, (pf(1) + cy) / 2), qs As Double() = DOnSheet(view, (qf(0) + cx) / 2, (qf(1) + cy) / 2)
                Dim eP As Object = view.DVLines2d.Item(i + 1), eQ As Object = view.DVLines2d.Item(j + 1)
                For Each firstP As Boolean In New Boolean() {True, False}
                    Dim d As Object
                    If firstP Then
                        d = sh.Dimensions.AddAngleBetweenObjects(DRef(eP), ps(0), ps(1), 0, False, DRef(eQ), qs(0), qs(1), 0, False)
                    Else
                        d = sh.Dimensions.AddAngleBetweenObjects(DRef(eQ), qs(0), qs(1), 0, False, DRef(eP), ps(0), ps(1), 0, False)
                    End If
                    Dim deg As Double = DDimValue(d) * 180.0 / Math.PI
                    readings.Add(CStr(Math.Round(deg, 2)))
                    If Math.Abs(deg - want) <= 0.05 OrElse Math.Abs(deg - (180.0 - want)) <= 0.05 Then Return d
                    d.Delete()
                Next
            Next
        Next
        Throw New Exception("no pair of the named edges sharing a corner reads " & CStr(want) & " degrees (read: " & String.Join(", ", readings.ToArray()) & "); view edges " & DDump(view))
    End Function
    ' A dimension between two model points that are not an edge of the bounding box (a hole center, an inner wall), placed by
    ' position. Measured on Solid Edge 2026 (our Solid Edge test PC, 2026-11-26): a view's 2D coordinates (metres) are the model's own, centered on its
    ' bounding box, so a model point maps into a view by dropping one axis. Each point picks the circle centered on it, or else the
    ' edge through it square to the dimension. AddDistanceBetweenObjects then reads different distances by key point: key points on
    ' both read circle to circle and most edge to circle distances, an edge's key point can read to its end instead (7.07 for 5),
    ' and two parallel edges read their gap with key points off. So each variant is placed and read back, the first that reads the
    ' recipe's value stays, and the others are deleted.
    Private Function DByPosition(ByVal sh As Object, ByVal views As List(Of Object), ByVal spec As Dictionary(Of String, Object), ByVal want As Double) As Object
        Dim pts As Object() = DList(spec("between"))
        Dim c As Object() = DList(spec("centre"))
        Dim p0(2), p1(2) As Double
        For k As Integer = 0 To 2
            p0(k) = (DNum(DList(pts(0))(k)) - DNum(c(k))) / 1000
            p1(k) = (DNum(DList(pts(1))(k)) - DNum(c(k))) / 1000
        Next
        Dim along As Integer = 0
        For k As Integer = 1 To 2
            If Math.Abs(p1(k) - p0(k)) > Math.Abs(p1(along) - p0(along)) Then along = k
        Next
        Dim tried As New List(Of String)()
        Dim pairs As Integer()() = {New Integer() {0, 1}, New Integer() {0, 2}, New Integer() {1, 2}}
        For Each view As Object In views
            Dim vs As Double = 1.0
            Try
                vs = CDbl(view.ScaleFactor)
            Catch
            End Try
            For Each ax As Integer() In pairs
                If ax(0) <> along AndAlso ax(1) <> along Then Continue For
                For Each su As Integer In New Integer() {1, -1}
                    For Each sv As Integer In New Integer() {1, -1}
                        ' the natural signs (+1, +1) come first, so a mirror-image pick is only reached when the natural one has no objects
                        Dim u0 As Double = vs * su * p0(ax(0)), v0 As Double = vs * sv * p0(ax(1)), u1 As Double = vs * su * p1(ax(0)), v1 As Double = vs * sv * p1(ax(1))
                        Dim alongU As Boolean = (ax(0) = along)
                        Dim o0 As Object = DObjectAt(view, u0, v0, alongU), o1 As Object = DObjectAt(view, u1, v1, alongU)
                        If o0 Is Nothing OrElse o1 Is Nothing Then Continue For
                        Dim c0 As Boolean = DIsCircle(o0), c1 As Boolean = DIsCircle(o1)
                        Dim variants As New List(Of Boolean())()
                        If c0 AndAlso c1 Then
                            variants.Add(New Boolean() {True, True})
                        ElseIf c0 OrElse c1 Then
                            variants.Add(New Boolean() {True, True})
                            variants.Add(New Boolean() {Not c0, Not c1})
                            variants.Add(New Boolean() {False, False})
                        Else
                            variants.Add(New Boolean() {False, False})
                            variants.Add(New Boolean() {True, True})
                        End If
                        For Each kp As Boolean() In variants
                            For Each swap As Boolean In New Boolean() {False, True}
                                Dim d As Object = Nothing
                                Dim before As Integer = CInt(sh.Dimensions.Count)
                                Try
                                    Dim q0 As Double() = DOnSheet(view, u0, v0), q1 As Double() = DOnSheet(view, u1, v1)
                                    If swap Then
                                        d = sh.Dimensions.AddDistanceBetweenObjects(DRef(o1), q1(0), q1(1), 0, kp(1), DRef(o0), q0(0), q0(1), 0, kp(0))
                                    Else
                                        d = sh.Dimensions.AddDistanceBetweenObjects(DRef(o0), q0(0), q0(1), 0, kp(0), DRef(o1), q1(0), q1(1), 0, kp(1))
                                    End If
                                    Dim got As Double = DDimValue(d) * 1000
                                    If Math.Abs(got - want) <= 0.01 Then Return d
                                    tried.Add(Math.Round(got, 3).ToString(System.Globalization.CultureInfo.InvariantCulture))
                                Catch ex As Exception
                                    tried.Add("error")
                                End Try
                                ' a rejected variant must leave the sheet as it was: a stray dimension would be saved with the drawing
                                Try
                                    If d IsNot Nothing Then d.Delete()
                                Catch
                                End Try
                                If CInt(sh.Dimensions.Count) <> before Then Throw New Exception("a rejected " & CStr(want) & " mm dimension variant could not be removed from the sheet")
                            Next
                        Next
                    Next
                Next
            Next
        Next
        Throw New Exception("no view shows a circle or edge at both points of the " & CStr(want) & " mm dimension that reads " & CStr(want) & _
                            If(tried.Count > 0, " (read " & String.Join(", ", tried.ToArray()) & ")", " (no view has an object at both points)"))
    End Function
    Private Function DIsCircle(ByVal o As Object) As Boolean
        Try
            Dim r As Double = CDbl(o.Radius)
            Return r > 0
        Catch
            Return False
        End Try
    End Function
    ' The circle centered on (u, v) in a view (metres), or else the edge through (u, v) that is square to the dimension: a vertical
    ' edge for a dimension along the view's horizontal axis, a horizontal one otherwise. Nothing when the view has neither.
    Private Function DObjectAt(ByVal view As Object, ByVal u As Double, ByVal v As Double, ByVal alongU As Boolean) As Object
        Const tol As Double = 0.000002
        Dim circles As Object = view.DVCircles2d
        For i As Integer = 1 To CInt(circles.Count)
            Dim cx, cy As Double
            circles.Item(i).GetCenterPoint(cx, cy)
            If Math.Abs(cx - u) < tol AndAlso Math.Abs(cy - v) < tol Then Return circles.Item(i)
        Next
        Dim all As List(Of Double()) = DLines(view)
        For i As Integer = 0 To all.Count - 1
            Dim l As Double() = all(i)
            If alongU Then
                If Math.Abs(l(2) - l(0)) < tol AndAlso Math.Abs(l(0) - u) < tol AndAlso v >= Math.Min(l(1), l(3)) - tol AndAlso v <= Math.Max(l(1), l(3)) + tol Then Return view.DVLines2d.Item(i + 1)
            Else
                If Math.Abs(l(3) - l(1)) < tol AndAlso Math.Abs(l(1) - v) < tol AndAlso u >= Math.Min(l(0), l(2)) - tol AndAlso u <= Math.Max(l(0), l(2)) + tol Then Return view.DVLines2d.Item(i + 1)
            End If
        Next
        Return Nothing
    End Function
    Private Sub DDraftRun(ByVal app As Object, ByVal id As String, ByVal data As Dictionary(Of String, Object), ByVal row As Dictionary(Of String, Object))
        Dim notes As New List(Of String)()
        Dim models As New Dictionary(Of String, Dictionary(Of String, Object))()
        For Each m As Object In DList(data("models"))
            Dim md As Dictionary(Of String, Object) = DDict(m)
            models(CStr(md("name"))) = md
            DBuildModel(app, md)
        Next
        Dim dft As Object = Nothing
        Dim sheetsData As Object() = DList(data("sheets"))
        Dim dftPath As String = Path.Combine(RunFolder, id & ".dft")
        Dim pdfPath As String = Path.Combine(RunFolder, id & ".pdf")
        Dim files As New List(Of String)()
        Dim dimRecords As New List(Of Object)()
        Dim viewCounts As New List(Of Object)()
        Dim extentBefore As String = ""
        Try
            stepName = "Documents.Add draft"
            dft = NewDocument(app, "SolidEdge.DraftDocument")
            Dim links As New Dictionary(Of String, Object)()
            Dim projection As String = ""
            Try
                Dim pv As Integer = CInt(dft.FilePreferences.DVProjectionAngle)
                projection = Convert.ToString([Enum].GetName(ApiType("DrawingViewProjectionAngleConstants"), pv)) & "=" & CStr(pv)
            Catch ex As Exception
                projection = "unknown"
            End Try
            notes.Add("projection angle " & projection)
            Dim firstAngle As Boolean = projection.ToLowerInvariant().Contains("first")
            Dim number As Integer = 0
            For Each s As Object In sheetsData
                number += 1
                Dim sd As Dictionary(Of String, Object) = DDict(s)
                stepName = "sheet " & CStr(number)
                Dim sh As Object
                If number = 1 Then
                    sh = dft.ActiveSheet
                Else
                    sh = dft.Sheets.Add("Sheet" & CStr(number), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value)
                    sh.Activate()
                End If
                sh.SheetSetup.SheetSizeOption = DSheetCode(CStr(sd("size")), CStr(sd("orientation")))
                Dim background As String = DMatchBackground(dft, sh)
                notes.Add("sheet " & CStr(number) & " background: " & If(background = "", "none (the template has none of this size)", background))
                Dim w As Double = CDbl(sh.SheetSetup.SheetWidth), h As Double = CDbl(sh.SheetSetup.SheetHeight)
                Dim modelName As String = CStr(sd("model"))
                Dim model As Dictionary(Of String, Object) = models(modelName)
                Dim modelPath As String = Path.Combine(RunFolder, CStr(model("file")))
                If Not links.ContainsKey(modelPath) Then links(modelPath) = dft.ModelLinks.Add(modelPath)
                Dim ml As Object = links(modelPath)
                Dim isAssembly As Boolean = (CStr(model("kind")) = "assembly")
                Dim viewObjs As New List(Of Object)()
                Dim viewTypes As New List(Of String)()
                Dim baseView As Object = Nothing
                Dim baseScale As Double = 1.0
                Dim bw As Double = 0, bh As Double = 0
                Dim bx As Double = 0, by As Double = h * 0.5
                For Each vv As Object In DList(sd("views"))
                    Dim v As Dictionary(Of String, Object) = DDict(vv)
                    Dim t As String = CStr(v("type"))
                    stepName = "sheet " & CStr(number) & " view " & t
                    Dim scale As Double = If(DHas(v, "scale"), DScale(v("scale")), baseScale)
                    Dim dv As Object = Nothing
                    If t = "base" Then
                        Dim orient As Integer = 4
                        If DHas(v, "orientation") Then
                            Dim o As String = CStr(v("orientation"))
                            If o = "Top" Then orient = 1
                            If o = "Front" Then orient = 4
                        ElseIf modelName = "D06a" Then
                            orient = 1
                        End If
                        bx = 0.05 + 0.04
                        If baseView Is Nothing AndAlso viewObjs.Count = 0 Then
                            bx = If(w > 0.25, w * 0.30, w * 0.38)
                        End If
                        If isAssembly Then
                            dv = sh.DrawingViews.AddAssemblyView(ml, orient, scale, bx, by, 0, "", False, 0)
                        Else
                            dv = sh.DrawingViews.AddPartView(ml, orient, scale, bx, by, 0)
                        End If
                        If baseView Is Nothing Then
                            baseView = dv
                            baseScale = scale
                        End If
                        Dim x0, y0, x1, y1 As Double
                        dv.Range(x0, y0, x1, y1)
                        bw = x1 - x0
                        bh = y1 - y0
                    ElseIf t = "projected" OrElse t = "iso" Then
                        If baseView Is Nothing Then Throw New Exception("a projected view needs a base view")
                        Dim ratio As Double = scale / baseScale
                        Dim fold As Integer
                        Dim px As Double, py As Double
                        Dim dir As String = If(t = "iso", "iso", If(DHas(v, "direction"), CStr(v("direction")), If(CStr(v("orientation")) = "Top", "vertical", If(CStr(v("orientation")) = "Right", "beside", "iso"))))
                        If dir = "iso" Then
                            ' the isometric view (view orientation 9) of the whole model, at its own scale, a view of its own beside the others
                            If isAssembly Then
                                dv = sh.DrawingViews.AddAssemblyView(ml, 9, scale, w * 0.75, h * 0.62, 0, "", False, 0)
                            Else
                                dv = sh.DrawingViews.AddPartView(ml, 9, scale, w * 0.75, h * 0.62, 0)
                            End If
                        Else
                            Dim wantTop As Boolean = (dir = "vertical")
                            If wantTop Then
                                fold = If(firstAngle AndAlso DHas(v, "orientation"), 2, 1)
                                px = bx
                                py = by + If(fold = 1, 1, -1) * (bh / 2 + Math.Max(bw, bh) * ratio / 2 + 0.02)
                            Else
                                fold = If(firstAngle AndAlso DHas(v, "orientation"), 4, 3)
                                px = bx + If(fold = 3, 1, -1) * (bw / 2 + Math.Max(bw, bh) * ratio / 2 + 0.02)
                                py = by
                            End If
                            dv = sh.DrawingViews.AddByFold(baseView, fold, px, py)
                            If Math.Abs(ratio - 1.0) > 0.000001 Then
                                ' Measured on Solid Edge 2026: a folded view stays aligned with its parent, and ScaleFactor on any
                                ' aligned view rescales every view of the group (D07a came out with all views at 2:1). Selecting the
                                ' folded view and DrawingViews.Unalign() frees it first; its own scale then holds after a reopen.
                                stepName = "sheet " & CStr(number) & " view " & t & " Unalign"
                                app.ActiveSelectSet.RemoveAll()
                                app.ActiveSelectSet.Add(dv)
                                sh.DrawingViews.Unalign()
                                app.ActiveSelectSet.RemoveAll()
                                dv.ScaleFactor = scale
                            End If
                        End If
                    ElseIf t = "section" Then
                        Dim cp As Object = baseView.CuttingPlanes.Add()
                        Dim bx0, by0 As Double
                        baseView.GetOrigin(bx0, by0)
                        Dim lx As Double = bx0 + DNum(DDict(v("line"))("x")) / 1000 * baseScale
                        Dim ly0 As Double = by0 - bh / 2 - 0.01, ly1 As Double = by0 + bh / 2 + 0.01
                        If DHas(sd, "x_min") Then
                            ' A part not centered on x = 0: measure the cut from the left edge of the base view, which is the part's lowest x.
                            ' Measured on Solid Edge 2026 (D15a): the view's Range reaches about 7 mm past its edges, so a cut measured
                            ' from it missed the 5 mm plate and the section came out empty; the edges themselves (relative to the origin) are used.
                            Dim edges As List(Of Double()) = DLines(baseView)
                            If edges.Count = 0 Then Throw New Exception("the base view shows no straight edge to measure the cut from")
                            Dim minX As Double = Double.MaxValue, minY As Double = Double.MaxValue, maxY As Double = Double.MinValue
                            For Each e As Double() In edges
                                minX = Math.Min(minX, Math.Min(e(0), e(2)))
                                minY = Math.Min(minY, Math.Min(e(1), e(3)))
                                maxY = Math.Max(maxY, Math.Max(e(1), e(3)))
                            Next
                            lx = bx0 + minX + (DNum(DDict(v("line"))("x")) - DNum(sd("x_min"))) / 1000 * baseScale
                            ly0 = by0 + minY - 0.01
                            ly1 = by0 + maxY + 0.01
                        End If
                        cp.Profile.Lines2d.AddBy2Points(lx, ly0, lx, ly1)
                        cp.Caption = "A"
                        dv = cp.CreateView(0)
                        dv.SetOrigin(bx0 + bw / 2 + 0.04 + bw / 2, by0)
                    ElseIf t = "detail" Then
                        Dim bx0, by0 As Double
                        baseView.GetOrigin(bx0, by0)
                        Dim radius As Double = DNum(v("diameter")) / 2000 * baseScale
                        ' Measured on Solid Edge 2026 (D01e): a centre from the view origin and the view size, or from the view's Range
                        ' (which reaches about 7 mm past the edges), put the detail circle off the corner and the detail view came out empty;
                        ' the top right corner is taken from the view's own edges (relative to its origin).
                        Dim edges As List(Of Double()) = DLines(baseView)
                        If edges.Count = 0 Then Throw New Exception("the base view shows no straight edge to find its corner from")
                        Dim maxX As Double = Double.MinValue, maxY As Double = Double.MinValue
                        For Each e As Double() In edges
                            maxX = Math.Max(maxX, Math.Max(e(0), e(2)))
                            maxY = Math.Max(maxY, Math.Max(e(1), e(3)))
                        Next
                        Dim cx As Double = bx0 + maxX, cy As Double = by0 + maxY
                        dv = sh.DrawingViews.AddDetailView(baseView, cx, cy, radius, scale, bx0 + bw / 2 + 0.05, by0 + bh / 2 + 0.03, False)
                    Else
                        Throw New Exception("view type " & t)
                    End If
                    viewObjs.Add(dv)
                    viewTypes.Add(t)
                    If DHas(v, "labels") AndAlso CBool(v("labels")) Then
                        Try
                            dv.DisplayCaption = True
                        Catch ex As Exception
                            notes.Add("view label not settable: " & ex.Message)
                        End Try
                    End If
                Next
                viewCounts.Add(viewObjs.Count)
                stepName = "sheet " & CStr(number) & " fit the views on the sheet"
                ' Measured on Solid Edge 2026 (D15a): a section view takes its final size only when the drawing updates (27 mm
                ' tall before, 132 mm after), so the views are measured after an update.
                Try
                    dft.UpdateAll(True)
                Catch ex As Exception
                    notes.Add("UpdateAll before fitting: " & ex.Message)
                End Try
                If DViewsFit(viewObjs, w, h) Then DFitViews(viewObjs, w, h)
                Dim blocks As List(Of Double()) = DBlocks(sh, w, h)
                Dim layoutProblem As String = DLayoutProblem(viewObjs, viewTypes, blocks, w, h)
                If layoutProblem <> "" Then
                    notes.Add("sheet " & CStr(number) & " layout: " & layoutProblem)
                    DPackViews(app, sh, viewObjs, viewTypes, w, h, blocks, notes)
                End If
                Try
                    dft.UpdateAll(True)
                Catch ex As Exception
                    notes.Add("UpdateAll: " & ex.Message)
                End Try
                For Each dd As Object In DList(sd("dimensions"))
                    stepName = "sheet " & CStr(number) & " dimension"
                    Dim spec As Dictionary(Of String, Object) = DDict(dd)
                    Dim target As New List(Of Object)()
                    If DHas(spec, "view") AndAlso viewObjs.Count > 1 Then target.Add(viewObjs(0))
                    target.Add(viewObjs(If(DHas(spec, "view") AndAlso viewObjs.Count > 1, viewObjs.Count - 1, 0)))
                    If Not DHas(spec, "view") Then
                        target.Clear()
                        For Each vo As Object In viewObjs
                            target.Add(vo)
                        Next
                    End If
                    dimRecords.Add(DMakeDimension(sh, target, spec, modelName))
                Next
                For Each cc As Object In DList(sd("centerlines"))
                    stepName = "sheet " & CStr(number) & " centerline"
                    Dim cview As Object = viewObjs(viewObjs.Count - 1)
                    DMakeHoleCenterline(sh, cview)
                Next
                If DHas(sd, "note") Then
                    stepName = "sheet " & CStr(number) & " note"
                    Dim note As Dictionary(Of String, Object) = DDict(sd("note"))
                    Dim x0, y0, x1, y1 As Double
                    baseView.Range(x0, y0, x1, y1)
                    Dim topIdx As Integer = 0
                    Dim allLines As List(Of Double()) = DLines(baseView)
                    For i As Integer = 0 To allLines.Count - 1
                        If Math.Abs(allLines(i)(3) - allLines(i)(1)) < 0.0000001 AndAlso (topIdx = 0 OrElse allLines(i)(1) > allLines(topIdx - 1)(1)) Then topIdx = i + 1
                    Next
                    If topIdx = 0 Then Throw New Exception("the base view has no horizontal top edge")
                    Dim tl As Object = baseView.DVLines2d.Item(topIdx)
                    Dim tline As Double() = allLines(topIdx - 1)
                    Dim tmid As Double() = DOnSheet(baseView, (tline(0) + tline(2)) / 2, tline(1))
                    ' The note: a rectangle balloon whose text is the note and whose leader ends on the top edge. Measured on Solid Edge 2026:
                    ' Leaders.Add leaves the document unsaveable (TabletPC inking error), the rectangle balloon saves, exports to PDF and reads back.
                    Dim balloonTypes As Type = ApiType("DimBalloonTypeConstants")
                    ' Measured: AddByTerminator then SetFreeSpacePoint left the text on the edge with no leader, and a plain rectangle
                    ' balloon is a small box over part of the text. Balloons.Add with Leader on and SetTerminator draws the leader from
                    ' the edge to the text, and RectangleMatchTextWidth frames the whole text.
                    Dim calloutType As Object = [Enum].Parse(balloonTypes, "igDimBalloonRectangleMatchTextWidth")
                    notes.Add("note drawn as a rectangle balloon with a leader to the top edge")
                    Dim bal As Object = sh.Balloons.Add(x1 + 0.03, y1 + 0.02, 0)
                    bal.BalloonType = CInt(calloutType)
                    bal.BalloonText = CStr(note("text"))
                    bal.Leader = True
                    bal.SetTerminator(DRef(tl), tmid(0), tmid(1), 0, True)
                End If
                If DHas(sd, "parts_list") Then
                    stepName = "sheet " & CStr(number) & " parts list"
                    Dim pls As Object = Nothing
                    Dim last As String = ""
                    For Each holder As Object In New Object() {dft, sh, baseView}
                        Try
                            pls = holder.PartsLists
                            If pls IsNot Nothing Then Exit For
                        Catch ex As Exception
                            last = ex.Message
                        End Try
                    Next
                    If pls Is Nothing Then Throw New Exception("no PartsLists collection on the draft document, sheet or view: " & last)
                    Dim balloons As Integer = If(DList(sd("balloons")).Length > 0, 1, 0)
                    Dim pl As Object = pls.Add(baseView, "", balloons, 1)
                    pl.SetOrigin(w - 0.12, h - 0.03)
                    pl.Update()
                End If
            Next
            If DHas(data, "edit") Then
                stepName = "edit the part and update the drawing"
                Dim edit As Dictionary(Of String, Object) = DDict(data("edit"))
                Dim v1 As Object = dft.Sheets.Item(1).DrawingViews.Item(1)
                Dim a0, b0, a1, b1 As Double
                v1.Range(a0, b0, a1, b1)
                extentBefore = CStr(Math.Round((a1 - a0) * 1000, 3)) & " x " & CStr(Math.Round((b1 - b0) * 1000, 3))
                Dim partFile As String = Path.Combine(RunFolder, CStr(DDict(DList(data("models"))(0))("file")))
                Dim partDoc As Object = app.Documents.Open(partFile)
                Try
                    Dim ext As Object = partDoc.Models.Item(1).ExtrudedProtrusions.Item(1)
                    Try
                        ext.Depth = DNum(edit("distance")) / 1000
                    Catch ex As Exception
                        Dim names As New List(Of String)()
                        For Each mi As System.Reflection.MemberInfo In ApiType("ExtrudedProtrusion").GetMembers()
                            If System.Text.RegularExpressions.Regex.IsMatch(mi.Name, "Depth|Length|Distance|Extent|Dimension|Offset") Then names.Add(mi.Name)
                        Next
                        Throw New Exception("ExtrudedProtrusion length not settable (" & ex.Message & "); members: " & String.Join(" ", names.ToArray()))
                    End Try
                    BlankProperties(partDoc)
                    partDoc.Save()
                    ' The part's STEP copy follows the edit, so it stays the reference for the saved part.
                    BlankProperties(partDoc)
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
                Dim extentAfter As String = CStr(Math.Round((a1 - a0) * 1000, 3)) & " x " & CStr(Math.Round((b1 - b0) * 1000, 3))
                notes.Add("view extent before the part edit " & extentBefore & " mm, after " & extentAfter & " mm")
                If extentBefore = extentAfter Then Throw New Exception("the drawing view did not change when its part was edited (" & extentBefore & " mm)")
            End If
            ' title block fields: the recipe's own values; author and company are the fixed builder identity
            stepName = "title block"
            BlankProperties(dft)
            dft.SummaryInfo.Author = "Fixture Builder"
            dft.SummaryInfo.Company = "Fixture Builder"
            Dim tb2 As Object = data("title_block")
            If TypeOf tb2 Is Dictionary(Of String, Object) Then
                Dim t2 As Dictionary(Of String, Object) = DDict(tb2)
                If DHas(t2, "title") Then dft.SummaryInfo.Title = CStr(t2("title"))
                If DHas(t2, "part_number") Then dft.SummaryInfo.DocumentNumber = CStr(t2("part_number"))
                If DHas(t2, "designer") Then dft.SummaryInfo.Manager = CStr(t2("designer"))
            End If
            stepName = "SaveAs draft"
            dft.SaveAs(dftPath)
            files.Add(id & ".dft")
            stepName = "SaveAs PDF"
            DSavePdfAllSheets(app, dft, pdfPath)
            files.Add(id & ".pdf")
            If DHas(data, "export") Then
                stepName = "export DXF"
                files.AddRange(DExportDxf(dft, id, sheetsData.Length))
            End If
        Finally
            If dft IsNot Nothing Then dft.Close(False, System.Reflection.Missing.Value, False)
        End Try
        stepName = "draft readback"
        Dim problems As List(Of String) = DReadback(app, id, dftPath, data, dimRecords, notes, pdfPath)
        Dim pdfInfo As New FileInfo(pdfPath)
        If Not pdfInfo.Exists OrElse pdfInfo.Length < 600 Then problems.Add("the exported PDF is empty (" & CStr(If(pdfInfo.Exists, pdfInfo.Length, -1)) & " bytes)")
        Dim pdfPages As Integer = If(pdfInfo.Exists, DPdfPageCount(pdfPath), 0)
        If pdfInfo.Exists AndAlso pdfPages <> sheetsData.Length Then problems.Add("the exported PDF has " & pdfPages & " page(s) for " & sheetsData.Length & " sheet(s)")
        row("measured") = New Dictionary(Of String, Object) From {{"sheets", sheetsData.Length}, {"views", viewCounts.ToArray()}, {"dimensions", dimRecords.ToArray()}, {"pdf_bytes", pdfInfo.Length}, {"pdf_pages", pdfPages}}
        row("observations") = notes.ToArray()
        If problems.Count > 0 Then
            row("status") = "fail"
            row("mismatches") = problems
            Throw New Exception(String.Join("; ", problems.ToArray()))
        End If
        For Each m As Object In DList(data("models"))
            Dim md As Dictionary(Of String, Object) = DDict(m)
            For Each part As Object In DList(md("parts"))
                files.Add(CStr(DDict(part)("id")) & ".par")
                If File.Exists(Path.Combine(RunFolder, CStr(DDict(part)("id")) & ".step")) Then files.Add(CStr(DDict(part)("id")) & ".step")
            Next
            If CStr(md("kind")) = "assembly" Then
                files.Add(CStr(md("file")))
                If File.Exists(Path.Combine(RunFolder, Path.ChangeExtension(CStr(md("file")), ".step"))) Then files.Add(Path.ChangeExtension(CStr(md("file")), ".step"))
            End If
        Next
        row("files") = files.ToArray()
    End Sub
    Private Function DExportDxf(ByVal dft As Object, ByVal id As String, ByVal sheetCount As Integer) As List(Of String)
        Dim made As New List(Of String)()
        If sheetCount <= 1 Then
            dft.SaveCopyAs(Path.Combine(RunFolder, id & ".dxf"))
            made.Add(id & ".dxf")
        Else
            Dim folder As String = Path.Combine(RunFolder, id & "-dxf")
            Directory.CreateDirectory(folder)
            For n As Integer = 1 To sheetCount
                dft.Sheets.Item(n).Activate()
                dft.SaveCopyAs(Path.Combine(folder, id & "-sheet" & CStr(n) & ".dxf"))
            Next
            Dim asm As System.Reflection.Assembly = System.Reflection.Assembly.Load("System.IO.Compression.FileSystem, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b77a5c561934e089")
            Dim zipType As Type = asm.GetType("System.IO.Compression.ZipFile")
            zipType.GetMethod("CreateFromDirectory", New Type() {GetType(String), GetType(String)}).Invoke(Nothing, New Object() {folder, Path.Combine(RunFolder, id & ".zip")})
            made.Add(id & ".zip")
        End If
        For Each f As String In made
            If New FileInfo(Path.Combine(RunFolder, f)).Length = 0 Then Throw New Exception("export " & f & " is empty")
        Next
        Return made
    End Function
    ' Measured on Solid Edge 2026: DraftDocument.SaveAs(.pdf) writes only the active sheet while the application option
    ' seApplicationGlobalDraftSaveAsPDFSheetOptions is ActiveSheet (0, the installed default). The option is set to AllSheets for
    ' the export and put back to the value it had, so the person's own Solid Edge setting is unchanged afterwards (it persists
    ' across restarts). The value goes back as CInt(before): passing the variable itself late-bound sends it by reference,
    ' which SetGlobalParameter ignores without an error (measured: the option stayed AllSheets after a restart).
    Private Sub DSavePdfAllSheets(ByVal app As Object, ByVal doc As Object, ByVal pdfPath As String)
        Dim key As Object = ApiConstant("ApplicationGlobalConstants", "seApplicationGlobalDraftSaveAsPDFSheetOptions")
        Dim before As Object = Nothing
        app.GetGlobalParameter(key, before)
        app.SetGlobalParameter(key, CInt(ApiConstant("DraftSaveAsPDFSheetOptionsConstants", "seDraftSaveAsPDFSheetOptionsConstantsAllSheets")))
        Try
            doc.SaveAs(pdfPath)
        Finally
            app.SetGlobalParameter(key, CInt(before))
        End Try
        Dim after As Object = Nothing
        app.GetGlobalParameter(key, after)
        If CInt(after) <> CInt(before) Then Throw New Exception("the Solid Edge PDF sheet option could not be put back to " & CStr(before) & " (it is " & CStr(after) & "): set it in Solid Edge under Save As PDF options")
    End Sub

    ' Pages in a PDF: the largest /Count of its page tree (the root counts every page); without one, the /Type /Page objects.
    Private Function DPdfPageCount(ByVal pdfPath As String) As Integer
        Dim text As String = System.Text.Encoding.GetEncoding(28591).GetString(File.ReadAllBytes(pdfPath))
        Dim best As Integer = 0
        For Each m As System.Text.RegularExpressions.Match In System.Text.RegularExpressions.Regex.Matches(text, "/Type\s*/Pages\b[^>]*?/Count\s+(\d+)|/Count\s+(\d+)[^>]*?/Type\s*/Pages\b")
            Dim g As String = If(m.Groups(1).Success, m.Groups(1).Value, m.Groups(2).Value)
            best = Math.Max(best, CInt(g))
        Next
        If best > 0 Then Return best
        Return System.Text.RegularExpressions.Regex.Matches(text, "/Type\s*/Page(?![s\w])").Count
    End Function

    Private Function DReadback(ByVal app As Object, ByVal id As String, ByVal path As String, ByVal data As Dictionary(Of String, Object), ByVal dimRecords As List(Of Object), ByVal notes As List(Of String), ByVal pdfPath As String) As List(Of String)
        Dim problems As New List(Of String)()
        Dim doc As Object = Nothing
        Try
            doc = app.Documents.Open(path)
            Dim sheetsData As Object() = DList(data("sheets"))
            Dim sheetCount As Integer = CInt(doc.Sheets.Count)
            Dim workSheets As New List(Of Object)()
            For i As Integer = 1 To sheetCount
                Dim sh As Object = doc.Sheets.Item(i)
                If CInt(sh.SectionType) = 0 Then workSheets.Add(sh)
            Next
            If workSheets.Count <> sheetsData.Length Then problems.Add("sheets: read back " & CStr(workSheets.Count) & ", expected " & CStr(sheetsData.Length))
            Dim dimsTotal As Integer = 0
            Dim recordIndex As Integer = 0
            For i As Integer = 0 To Math.Min(workSheets.Count, sheetsData.Length) - 1
                Dim sh As Object = workSheets(i)
                Dim sd As Dictionary(Of String, Object) = DDict(sheetsData(i))
                Dim expectViews As Integer = DList(sd("views")).Length
                Dim gotViews As Integer = CInt(sh.DrawingViews.Count)
                If gotViews <> expectViews Then problems.Add("sheet " & CStr(i + 1) & " views: read back " & CStr(gotViews) & ", expected " & CStr(expectViews))
                Dim code As Integer = DSheetCode(CStr(sd("size")), CStr(sd("orientation")))
                If CInt(sh.SheetSetup.SheetSizeOption) <> code Then problems.Add("sheet " & CStr(i + 1) & " size code: read back " & CStr(sh.SheetSetup.SheetSizeOption) & ", expected " & CStr(code))
                ' Everything drawn must be on the sheet: views, dimensions and balloons (their Range is in sheet coordinates).
                Dim sw As Double = CDbl(sh.SheetSetup.SheetWidth), shh As Double = CDbl(sh.SheetSetup.SheetHeight)
                For Each group As String() In New String()() {New String() {"DrawingViews", "view"}, New String() {"Dimensions", "dimension"}, New String() {"Balloons", "note"}}
                    Dim items As Object = CallByName(sh, group(0), CallType.Get)
                    For k As Integer = 1 To CInt(items.Count)
                        Dim r As Double() = DRange(items.Item(k))
                        If r(0) < -0.0005 OrElse r(1) < -0.0005 OrElse r(2) > sw + 0.0005 OrElse r(3) > shh + 0.0005 Then problems.Add("sheet " & CStr(i + 1) & " " & group(1) & " " & CStr(k) & " lies off the sheet: " & CStr(Math.Round(r(0) * 1000, 1)) & ", " & CStr(Math.Round(r(1) * 1000, 1)) & " .. " & CStr(Math.Round(r(2) * 1000, 1)) & ", " & CStr(Math.Round(r(3) * 1000, 1)) & " mm on a " & CStr(Math.Round(sw * 1000, 1)) & " x " & CStr(Math.Round(shh * 1000, 1)) & " mm sheet")
                    Next
                Next
                If CBool(sh.BackgroundVisible) Then
                    Dim bg As Object = sh.Background
                    If CInt(bg.SheetSetup.SheetSizeOption) <> CInt(sh.SheetSetup.SheetSizeOption) Then problems.Add("sheet " & CStr(i + 1) & " background " & CStr(bg.Name) & " is not the sheet's size")
                    For Each field As Object In bg.Balloons
                        If System.Text.RegularExpressions.Regex.IsMatch(Convert.ToString(field.BalloonText), "(?i)%\{[^}]*date") Then problems.Add("sheet " & CStr(i + 1) & " title block still prints a date: " & CStr(field.BalloonText))
                    Next
                End If
                Dim types As New List(Of String)()
                For k As Integer = 1 To gotViews
                    Dim vw As Object = sh.DrawingViews.Item(k)
                    Dim cap As String = ""
                    If CInt(vw.DrawingViewType) = 4 Then
                        Try
                            cap = " caption " & CStr(vw.CaptionDisplayedTextPrimary)
                        Catch ex As Exception
                        End Try
                    End If
                    types.Add(CStr(CInt(vw.DrawingViewType)) & "@" & CStr(Math.Round(CDbl(vw.ScaleFactor), 4)) & cap)
                Next
                notes.Add("sheet " & CStr(i + 1) & " " & CStr(sd("size")) & " " & CStr(sd("orientation")) & " " & CStr(Math.Round(CDbl(sh.SheetSetup.SheetWidth) * 1000, 1)) & "x" & CStr(Math.Round(CDbl(sh.SheetSetup.SheetHeight) * 1000, 1)) & " mm, view type@scale: " & String.Join(", ", types.ToArray()))
                ' The scale of each view, in the recipe's view order (the order they were placed): its own scale, or for a projected
                ' or section view without one the base view's scale. Views without either (an iso with no scale) are not checked.
                Dim baseScale As Double = 1.0
                Dim viewIndex As Integer = 0
                For Each vv As Object In DList(sd("views"))
                    Dim v As Dictionary(Of String, Object) = DDict(vv)
                    viewIndex += 1
                    Dim want As Double = -1
                    If DHas(v, "scale") Then
                        want = DScale(v("scale"))
                        If CStr(v("type")) = "base" AndAlso viewIndex = 1 Then baseScale = want
                    ElseIf CStr(v("type")) = "projected" OrElse CStr(v("type")) = "section" Then
                        want = baseScale
                    End If
                    If want > 0 AndAlso viewIndex <= gotViews Then
                        Dim got As Double = CDbl(sh.DrawingViews.Item(viewIndex).ScaleFactor)
                        If Math.Abs(got - want) > 0.000001 Then problems.Add("sheet " & CStr(i + 1) & " view " & CStr(viewIndex) & " scale: read back " & CStr(Math.Round(got, 4)) & ", expected " & CStr(Math.Round(want, 4)))
                    End If
                Next
                Dim expectCenterlines As Integer = DList(sd("centerlines")).Length
                If expectCenterlines > 0 AndAlso CInt(sh.CenterLines.Count) <> expectCenterlines Then problems.Add("sheet " & CStr(i + 1) & " centerlines: read back " & CStr(sh.CenterLines.Count) & ", expected " & CStr(expectCenterlines))
                Dim gotDims As Integer = CInt(sh.Dimensions.Count)
                dimsTotal += gotDims
                Dim expectDims As Integer = DList(sd("dimensions")).Length
                If gotDims <> expectDims Then problems.Add("sheet " & CStr(i + 1) & " dimensions: read back " & CStr(gotDims) & ", expected " & CStr(expectDims))
                If DHas(sd, "note") Then
                    Dim found As Boolean = False
                    For k As Integer = 1 To CInt(sh.Balloons.Count)
                        If CStr(sh.Balloons.Item(k).BalloonText).Contains(CStr(DDict(sd("note"))("text"))) Then found = True
                    Next
                    If Not found Then problems.Add("note text " & CStr(DDict(sd("note"))("text")) & " not found on the reopened sheet")
                End If
                If DHas(sd, "parts_list") Then
                    Dim plc As Integer = 0
                    For Each holder As Object In New Object() {doc, sh}
                        Try
                            plc = Math.Max(plc, CInt(holder.PartsLists.Count))
                        Catch ex As Exception
                        End Try
                    Next
                    If plc < 1 Then problems.Add("parts list missing after reopen")
                    Dim expectBalloons As Integer = DList(sd("balloons")).Length
                    If expectBalloons > 0 Then
                        Dim bc As Integer = CInt(sh.Balloons.Count)
                        If bc < expectBalloons Then problems.Add("balloons: read back " & CStr(bc) & ", expected " & CStr(expectBalloons))
                    End If
                End If
                ' Compare the reopened values with the values validated when each dimension was made.
                ' Keep the measured angle branch (including an accepted supplement) in degrees.
                For k As Integer = 1 To gotDims
                    If k <= expectDims AndAlso recordIndex + k - 1 < dimRecords.Count Then
                        Dim rec As Dictionary(Of String, Object) = DDict(dimRecords(recordIndex + k - 1))
                        Dim got As Double = DDimValue(sh.Dimensions.Item(k))
                        Dim angle As Boolean = CStr(rec("unit")) = "deg"
                        got *= If(angle, 180.0 / Math.PI, 1000.0)
                        Dim want As Double = CDbl(rec("got"))
                        If Double.IsNaN(got) OrElse Double.IsInfinity(got) OrElse Math.Abs(got - want) > If(angle, 0.05, 0.01) Then problems.Add("sheet " & CStr(i + 1) & " dimension " & CStr(k) & " value: read back " & CStr(got) & ", expected saved value " & CStr(want) & " " & CStr(rec("unit")))
                    End If
                Next
                recordIndex += expectDims
            Next
            Dim tbd As Object = data("title_block")
            If TypeOf tbd Is Dictionary(Of String, Object) Then
                Dim t2 As Dictionary(Of String, Object) = DDict(tbd)
                If DHas(t2, "title") AndAlso CStr(doc.SummaryInfo.Title) <> CStr(t2("title")) Then problems.Add("title: read back " & CStr(doc.SummaryInfo.Title) & ", expected " & CStr(t2("title")))
                If DHas(t2, "part_number") AndAlso CStr(doc.SummaryInfo.DocumentNumber) <> CStr(t2("part_number")) Then problems.Add("part number: read back " & CStr(doc.SummaryInfo.DocumentNumber) & ", expected " & CStr(t2("part_number")))
                If DHas(t2, "designer") AndAlso CStr(doc.SummaryInfo.Manager) <> CStr(t2("designer")) Then problems.Add("designer: read back " & CStr(doc.SummaryInfo.Manager) & ", expected " & CStr(t2("designer")))
            End If
            notes.Add("author/company read back: " & CStr(doc.SummaryInfo.Author) & " / " & CStr(doc.SummaryInfo.Company))
            If DHas(data, "edit") Then
                ' Measured on Solid Edge 2026: a PDF saved from the drawing in the session that updated it after a part edit is 16 bytes;
                ' the same export from the reopened drawing is the full page.
                doc.UpdateAll(True)
                DSavePdfAllSheets(app, doc, pdfPath)
            End If
        Finally
            If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
        End Try
        Return problems
    End Function
