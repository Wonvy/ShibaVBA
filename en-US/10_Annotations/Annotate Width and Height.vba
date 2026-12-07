'@id annotate-dimensions
'@name Annotate Width and Height
'@desc Annotates both the width and height of each selected shape in centimeters.
'@author Xiaowan Briefing
'@icon mso:PageSizeGallery

Option Explicit
Option Base 0

Sub bt_Mark_Size()
    On Error GoTo hexit
    bt_Mark_Width
    bt_Mark_Height
    Exit Sub
hexit:     WriteLog "bt_Mark_Size", Err.Number, Err.Description
End Sub

Sub bt_Mark_Width()
    On Error GoTo hexit
    Dim oSld As slide, oShp As shape
    Dim sText_A As shape, sText_B As shape
    Dim sLine_A1 As shape, sLine_A2 As shape
    Dim sLine_B1 As shape, sLine_B2 As shape
    Dim oOffset As Double
    oOffset = 14
    If ActiveWindow.Selection.Type = ppSelectionNone Then Exit Sub
    Set oSld = ActiveWindow.Selection.SlideRange(1)
    For Each oShp In ActiveWindow.Selection.ShapeRange
        With oShp
            Set sText_A = oSld.Shapes.AddTextbox(msoTextOrientationHorizontal, .left, .top - oOffset - 8, .width, 16)
            ShapeText_Set sText_A
            With sText_A
                .TextFrame.TextRange.Text = ConvertPointToCm(oShp.width) & " cm"
                .left = oShp.left + oShp.width / 2 - .width / 2
            End With
            Set sLine_A1 = oSld.Shapes.AddLine(.left, sText_A.top + sText_A.height / 2, _
                .left + .width, sText_A.top + sText_A.height / 2)
            LineStyle_Set sLine_A1, 2
            sLine_A1.ConnectorFormat.BeginConnect sText_A, 4
            Set sLine_A2 = oSld.Shapes.AddLine(.left, sText_A.top + sText_A.height / 2, _
                .left + .width, sText_A.top + sText_A.height / 2)
            LineStyle_Set sLine_A2, 1
            sLine_A2.ConnectorFormat.EndConnect sText_A, 2
        End With
    Next
    Exit Sub
hexit:     WriteLog "bt_Mark_Width", Err.Number, Err.Description
End Sub

Sub bt_Mark_Height()
    On Error GoTo hexit
    Dim oSld As slide, oShp As shape
    Dim sText_A As shape, sText_B As shape
    Dim sLine_A1 As shape, sLine_A2 As shape
    Dim sLine_B1 As shape, sLine_B2 As shape
    Dim oOffset As Double
    oOffset = 14
    
    If ActiveWindow.Selection.Type = ppSelectionNone Then Exit Sub
    Set oSld = ActiveWindow.Selection.SlideRange(1)
    
    For Each oShp In ActiveWindow.Selection.ShapeRange
        With oShp
            Set sText_B = oSld.Shapes.AddTextbox(msoTextOrientationHorizontal, .left - 8, .top, .width, 16)
            Call ShapeText_Set(sText_B)
            With sText_B
                .TextFrame.TextRange.Text = ConvertPointToCm(oShp.height) & " cm"
                .left = oShp.left - .width / 2 - oOffset
                .top = oShp.top + oShp.height / 2 - .height / 2
                .Rotation = 270
            End With
            
            Set sLine_B1 = oSld.Shapes.AddLine(sText_B.left + sText_B.width / 2, oShp.top, _
                sText_B.left + sText_B.width / 2, sText_B.top + sText_B.height / 2)
            LineStyle_Set sLine_B1, 1
            sLine_B1.ConnectorFormat.EndConnect sText_B, 4
            
            Set sLine_B2 = oSld.Shapes.AddLine(oShp.left - oOffset, oShp.top + oShp.height, _
                oShp.left - oOffset, sText_B.top + sText_B.height / 2)
            LineStyle_Set sLine_B2, 1
            sLine_B2.ConnectorFormat.EndConnect sText_B, 2
        End With
    Next
    Exit Sub
hexit:     WriteLog "bt_Mark_Height", Err.Number, Err.Description
End Sub

Function ShapeText_Set(oShp As shape)
    On Error GoTo hexit
    With oShp
        oShp.line.Visible = msoFalse
        With .TextFrame.TextRange
            .Text = "cm"
            .Font.size = 12
            .Font.Color.RGB = RGB(255, 0, 0)
            .Font.name = "Microsoft YaHei"
            .Font.NameFarEast = "Microsoft YaHei"
        End With
        With .TextFrame
            .MarginBottom = 0
            .MarginTop = 0
            .MarginRight = 4
            .MarginLeft = 4
            .AutoSize = ppAutoSizeShapeToFitText    ' 根据文字调整形状大小
            .WordWrap = msoFalse   ' 形状中的文字自动换行
        End With
        With .TextFrame.TextRange.ParagraphFormat
            .LineRuleWithin = msoTrue
            .SpaceWithin = 1
            .LineRuleBefore = msoFalse
            .SpaceBefore = 0
            .LineRuleAfter = msoFalse
            .SpaceAfter = 0
            .Alignment = ppAlignCenter
        End With
    End With
    Exit Function
hexit:     WriteLog "ShapeText_Set", Err.Number, Err.Description
End Function

Public Function ConvertPointToCm(ByVal pnt As Double) As Double
    ConvertPointToCm = Round(pnt * 0.03527778, 2)
End Function

Function LineStyle_Set(oShp As shape, oType As Integer)
    On Error GoTo hexit
    With oShp
        .line.Visible = msoTrue
        .line.foreColor.RGB = RGB(255, 0, 0)
        .line.Weight = 1.5
        
        Select Case oType
            Case 0 ' 无箭头
                .line.BeginArrowheadStyle = msoArrowheadNone
                .line.BeginArrowheadWidth = msoArrowheadWidthMedium
                .line.EndArrowheadStyle = msoArrowheadNone
                .line.EndArrowheadWidth = msoArrowheadWidthMedium
            Case 1 ' <——
                .line.BeginArrowheadStyle = msoArrowheadTriangle
                .line.BeginArrowheadWidth = msoArrowheadWidthMedium
                .line.EndArrowheadStyle = msoArrowheadNone
                .line.EndArrowheadWidth = msoArrowheadWidthMedium
            Case 2  ' ——>
                .line.BeginArrowheadStyle = msoArrowheadNone
                .line.BeginArrowheadWidth = msoArrowheadWidthMedium
                .line.EndArrowheadStyle = msoArrowheadTriangle
                .line.EndArrowheadWidth = msoArrowheadWidthMedium
            Case 3  ' <——>
                .line.BeginArrowheadStyle = msoArrowheadTriangle
                .line.BeginArrowheadWidth = msoArrowheadWidthMedium
                .line.EndArrowheadStyle = msoArrowheadTriangle
                .line.EndArrowheadWidth = msoArrowheadWidthMedium
            Case 4  ' <—— ·
                .line.BeginArrowheadStyle = msoArrowheadTriangle
                .line.BeginArrowheadWidth = msoArrowheadWidthMedium
                .line.EndArrowheadStyle = msoArrowheadOval
                .line.EndArrowheadWidth = msoArrowheadWidthMedium
            Case 5  ' · ——>
                .line.BeginArrowheadStyle = msoArrowheadOval
                .line.BeginArrowheadWidth = msoArrowheadWidthMedium
                .line.EndArrowheadStyle = msoArrowheadTriangle
                .line.EndArrowheadWidth = msoArrowheadWidthMedium
            Case Else ' ——
                .line.BeginArrowheadStyle = msoArrowheadTriangle
                .line.BeginArrowheadWidth = msoArrowheadWidthMedium
                .line.EndArrowheadStyle = msoArrowheadTriangle
                .line.EndArrowheadWidth = msoArrowheadWidthMedium
        End Select
        
    End With
    Exit Function
hexit:     WriteLog "LineStyle_Set", Err.Number, Err.Description
End Function

Private Sub WriteLog(ByVal errName As String, Optional ByVal ErrNumber As Long = 0, Optional ByVal ErrDescription As String = "")
    If ErrNumber = 0 And Err.Number <> 0 Then
        ErrNumber = Err.Number
        If ErrDescription = "" Then ErrDescription = Err.Description
    End If
    If ErrNumber <> 0 Then
        Debug.Print "[ShibaVBA] " & errName & " (" & ErrNumber & "): " & ErrDescription
    End If
End Sub

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAHsSURBVFhHY8AF5Ew8xaFMyo
'@thumb+ GcHJumZzxp5hlH1OVYJnRYWkS3GFKCjWObDCySu+PM4zvCoUYTB8ziWiosknsjzWNbA81jO4jDMe1B5vGo2DS6JcA6pb/aKrk3Gmo0kUDOWRHKohjI2/nz6wUWa0O52IGcfbw4KNjN4toqJG1SVHvbW2K3bNmybO
'@thumb+ 3atUsI4XXr1i3ZuHHjspqamjKoceQBs+hWG4u49lgGhv8Ma9asWf+fRHDy5Mn/8+fP74caRzqwSGgxNE9oDQSxQT6DmksU+Pr16/9bt26B6ZkzZ/aBDSQVABONESjhgNjkOODChQtg9ufPn//PmDGD9JCglgNAAO
'@thumb+ QIkkOCUgdcvHgRyoMAkNisWbOIDwlKHXDixIn/X758AbNB+NevX/9fvnz5v7e3twdoJDPIXLyAEgf8/fsXHAXnzp0D0zB8/fr1/8ePH/+fnZ3tC7YEH6DEAfjA79+//5eWlsaALcEHaOUAULSUlJREgi3BB0YdMO
'@thumb+ qAUQeMOmDUAaMOGHWAeVyrrll8qz+IvW7DhtVQ/VQBQAcAm/t4gKJFjKhpRF0RMARaRW0SFadNmdR+9uzZu8DWzG1KMLCvcPvQoUN3CbaI5Nxz2YDdJ1H94EoRAfssbqAQIxCzAzEbFTDIHJB5gw0wMAAAdsoafW
'@thumb+ dMdBoAAAAASUVORK5CYII=
