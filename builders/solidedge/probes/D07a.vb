' Probe the generic radial initializer on a drawing-view circle in an open D07a draft.
' Compile as a VB console application with Microsoft.VisualBasic and System references.
' No interop assembly is required. We leave the new dimension unsaved for inspection.
Imports System
Imports System.Runtime.InteropServices
Module D07aProbe
    <STAThread()> Public Sub Main()
        Dim app As Object = Marshal.GetActiveObject("SolidEdge.Application")
        Dim sheet As Object = app.ActiveDocument.ActiveSheet
        For Each view As Object In sheet.DrawingViews
            If CInt(view.DVCircles2d.Count) = 0 Then Continue For
            Dim init As Object = sheet.Dimensions.DimInitData
            init.ClearCreationData()
            init.SetType(2) ' DimTypeConstants.igDimTypeRadial, SDK value 2
            init.SetNumberOfParents(1)
            init.SetParentByIndex(0, view.DVCircles2d.Item(1), False, False, False, False, 0.0, 0.0, 0.0)
            Dim dimension As Object = sheet.Dimensions.AddDimension(init)
            Console.WriteLine("DimensionType=" & CStr(dimension.DimensionType) & "; Value(m)=" & CStr(dimension.Value))
            If CInt(dimension.DimensionType) <> 2 OrElse Math.Abs(CDbl(dimension.Value) - 0.005) > 0.000001 Then Throw New Exception("Expected a native R5 dimension")
            Return
        Next
        Throw New Exception("Open a D07a draft sheet with a drawing-view circle first")
    End Sub
End Module
