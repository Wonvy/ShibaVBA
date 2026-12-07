'@id annotate-top-margin
'@name Annotate Top Margin
'@desc Annotates the top margin distance from the selected shape to the top edge of the slide in centimeters.
'@author Xiaowan Briefing
'@icon mso:ObjectNudgeUp

Option Explicit
Option Base 0

Sub bt_Mark_Top()
    On Error GoTo hexit
    Dim oSld As slide, oShp As shape
    Dim sText_A As shape, sText_B As shape
    Dim sLine_A1 As shape, sLine_A2 As shape
    Dim sLine_B1 As shape, sLine_B2 As shape
    Dim oOffset As Double
    Dim Line_Diagonal As Double
    oOffset = 14
    If ActiveWindow.Selection.Type = ppSelectionNone Then Exit Sub
    Set oSld = ActiveWindow.Selection.SlideRange(1)
    For Each oShp In ActiveWindow.Selection.ShapeRange
        With oShp
            
            ' 文字
            Line_Diagonal = .left
            Set sText_A = oSld.Shapes.AddTextbox(msoTextOrientationHorizontal, .left, .top, .width, 16)
            Call ShapeText_Set(sText_A)
            With sText_A
                .TextFrame.TextRange.Text = ConvertPointToCm(Line_Diagonal) & " cm"
                .TextFrame.TextRange.ParagraphFormat.Alignment = ppAlignRight
                .left = oShp.left / 2 - .width / 2
                .top = oShp.top + oShp.height / 2 - .height - 5
            End With
            
            ' 辅助线
            Set sLine_A1 = oSld.Shapes.AddLine(.left + .width / 2, 0, .left + .width / 2, .top)
            Call LineStyle_Set(sLine_A1, 3)
            
        End With
    Next
    Exit Sub
hexit:     WriteLog "bt_Mark_Top", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAR/SURBVFhHYxh0wAcIsrOzV+
'@thumb+ Xl5S3Nzc1dQikuKChYnpiYOE9TU1MOagV+EBkZWXvx4sX/nz59+v/+/XuK8efPn//Pmzfvv4SEhBHUCvwgNDS07M6dO/+pCZYvX/6Fj49PH2oFfgBywI0bN6BaqQOWLl1KfQf8/fvn14/v3z5CuXgB1R3w79+/L3
'@thumb+ fvP+yqbmiL+Pnrz1aoME5AVQeALP/w+Xu7f8PmMuuiNesblp3O+fv372aoNFZANQcALf/84evP9oDm7YXutdueBXYe+u9cvelEy/Kzqf/+/sPpCKo4AGz555/tQc07C91qtz7zb9373695538/IO1ctelIx8pzSX
'@thumb+ //YXcExQ4AWf7u88/O4LYdxe61W5/7t+3779u0E4h3AB2xC+qIzQfaVp6OAzkCqP4vVCsYUOyA+/fvTfaqWVvgXrcNYjnQUpDlMOzXshviiJote8omr4/89OH9UahWMKDYAS1N9bFGKTN2Bfcc++/TuOO/d/22rT
'@thumb+ 5N2x8FdBwA8rcf8arbegbkMFCaEHLIL7t6/uQUqFYwoNgBvd0dCWYZsw4H9Rz/71G3dYOia5K2a+nyE6ETz/63y5zeaJU61cGzYfvd4N6T/+W9y+tvXjo7FaoVDCh2QF9PZ7JJ+qyj7g07jq08dCujsyrb0DZn7r
'@thumb+ GwSef+G0Y0Nt4+tdeyYsGJOve67W8UfCvabl4+Nw2qFQwoD4He3iTlqImNc/fcqf375/fxGZMnpppnzN4fNvHcf2X/qoY7V89N+vX33+rkCQe6uK1zkq5eOD0LqhUMKHZAdXVdSN+yXV7AFH4exJ8IDBEzqAMUvC
'@thumb+ prb185Pxsk/vrj95UMksZqx48eBfNhgGIH3Lp16/DXr59PQ7n/+3s6E5EdAAtyYPb78eTJ4x3Pnj1DqU4pdgA6wOUAXGDoOQAY5FCt2MHE/h4UBwDTAF4HLFu2jLoO6O1oTTHLnLMP5oDLZ47PgUphBUuWLPnOz8
'@thumb+ +vB7UCP4iJiano6Oh409fXdxWY/W4gY6DYjZ6e7uverk4h9oWLDoLKAf3o9vqyvIyayZMn30FXD8TXJ06ceLOysvK9ra2tKdQK/CAqKqrNw8OjHMjkAWJ+LJgPhJ0KFpwFOcAmpb8NyGcFYkGoPLpafhcXl3RHR0
'@thumb+ c1IJswsLGxsTMzMyMUXGzOhQsvR06/+t86dUInVAwnsLKycjU2NpaBcvEDoO8D3NzcHKBcXIDDNnPqMb/W3b/MYpoboWI4QVBQ0DRvb28bKBc/CAwMzAH2TcKgXFyAUdLYXU3ePNhMSMNWAiqGE6ipqZkoKSmJQL
'@thumb+ n4gYGBgR6wF6MC5VIFBAcHTwKGrDWUix+EhIQ0+/n5pUO5VAHAHBAETFuKUC5+AEytWsAo6Pf396/X0dGxADpojq6urg3QUbVeXl6Z1tbWHqA4BQUryGd2dnagNJMIVN+MrB5oBlx9QEDAZFlZWUmoFYQB0FAVoK
'@thumb+ Gm2traYkCD7DQ0NCSAfCOQ40CpGZSgQHHq6elpBcwxCvb29urAIDbBpR4oBxLjhho/mAADAwCjOWsGF2YnUAAAAABJRU5ErkJggg==
