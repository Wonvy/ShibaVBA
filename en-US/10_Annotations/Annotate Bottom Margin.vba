'@id annotate-bottom-margin
'@name Annotate Bottom Margin
'@desc Annotates the bottom margin distance from the selected shape to the bottom edge of the slide in centimeters.
'@author Xiaowan Briefing
'@icon mso:ObjectNudgeDown

Option Explicit
Option Base 0

Sub bt_Mark_Bottom()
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
            
            '文字
            Line_Diagonal = .left
            Set sText_A = oSld.Shapes.AddTextbox(msoTextOrientationHorizontal, .left, .top, .width, 16)
            Call ShapeText_Set(sText_A)
            With sText_A
                .TextFrame.TextRange.Text = ConvertPointToCm(Line_Diagonal) & " cm"
                .TextFrame.TextRange.ParagraphFormat.Alignment = ppAlignRight
                .left = oShp.left / 2 - .width / 2
                .top = oShp.top + oShp.height / 2 - .height - 5
            End With
            
            '辅助线
            Set sLine_A1 = oSld.Shapes.AddLine(.left + .width / 2, 0, .left + .width / 2, .top)
            Call LineStyle_Set(sLine_A1, 3)
            
        End With
    Next
    Exit Sub
hexit:     WriteLog "bt_Mark_Bottom", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAASESURBVFhH1Zd7TFtVGMDJEh
'@thumb+ P+IiaoMc0KGwiSQRGBFSgvuQPW12ihDzQ65OFkMwTZVKAdbdcCZcwOwmBjGYSMGGhrHCwwsHOOGmXsgZYtc0LBDkQXl62ySApDB71+pzlsDu3NSGsyf8lJ8537nfP97jnn3tz6PI1s4HA4pQKBQBMREREvFovbGQ
'@thumb+ xGEp/PV3C53D2JiYnsnJycY6GhobEikegIQRDCzMzMAsivpsqPjIyk4fmpyc7OLkGTsdnsqPDw8BdgopSwsLAXoUh0WlralpiYmI08Hi8pKCjoORBlMZnMTampqS9Dfqy7/OTkZCnKxyWogQmkGRkZyTj0CnBTjS
'@thumb+ CYiENqYMkSWSzWKzj0CikpKcK4uLhAHFIDe7gftqAIh+54Zuub6tq00vbeyJx9UtznFnRGYDtCcUhNcHDwFmhBOHSH77ayzsm32n8kWUUNDbjPLfhMxeKQGliBfenp6dk4dMcGouzkmPSIhUza1VCH+9wSEBAQjQ
'@thumb+ 4oDqnJy8tTFhYWDsAj9oFEIin/e8vNza2QiETlwTAhsfeTi0iAWaDTvJbwKgHXqtbmwxzlUqm0Mj8//wKsQBwuQQ1MVG42m8mpqSlyYmLisTY5OQm/4+Te90veTSjpGJI2WciXhArFqe6THbOzs//IR81ms5EtLS
'@thumb+ 0PAgMDn+xgI3M0iIqWpsYC5u42MxLYxJYpZqzfH8OX/hWDweDw9fV9cgFkTkWjrv6RAFemsF63UAp0dXU5/Pz8/scCDodjaXn5wZ84pBS4DywtLT3MRXgs0NnZWTFlm5Y7nU4HitcKTF63tKL+FafzRne3UTI2Nt
'@thumb+ aL4lU8FtBqta8z8pvFs/bFo07n8nxLk273I4FKpe2GpQPkbhqHbRqfZ7kJ1yyjx/FQFx4LNOh0uyILWvvF9ebm23O/151oPiRkvdf+DRIIF6vUP42PFl/44XZVetWZITqnUjOBV2QVjwXQksftaRvh1ZxfeOPQua
'@thumb+ r4kI00eBPCi2iMjM87qCxT1W0WVJtOCeuHyc18mXrtofRYoEaj2rm1+MTX4oYrJEc1+Cvxkb6Uq+y/Kjp8kdwu72nLkPd8zFebVsSHL5G0zA+V41cvN+OhLjwWON3zWWl0cfvRrNrzpAAaX/353A6NaTGr+guSrz
'@thumb+ HNQbworPsK5Ey/hQjkb8/YrHo81IXHAisrK9/1DN98h5D1GflQVFD7JblDcxaaiUQSQu0QyVEOzm1XDlT+bHfIIP8uHurCYwHMaO+IrZCQ9xn4UDyr5pxLAK0IbMs9nmpAdcu+KIOnwY7zH+ItARImv9I7MlNIyP
'@thumb+ r1SEKoNZNs5eA8Tz1QPXtnvgquP3bnq3hNAIEkTl+aLti2/8ynnANn57gHBg/+Ynco3BVHeFUAAcW+beu7XETnVOycunVPQ1Uc4XUBxP0FxzU47QYofgd3ueU/EVgP6xawWq14qHdYlwD6hpuensZDvYNer/8DBK
'@thumb+ JwCWrQV3Fra+sSDFpA5p42o9G4oFKp7oaEhDBwCWrgT+TzdDo9Bi2ZN5q/v38UKk6j0XxxiacJH5+/ABnDZ7bX/mLZAAAAAElFTkSuQmCC
