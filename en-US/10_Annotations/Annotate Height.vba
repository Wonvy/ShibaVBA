'@id annotate-height
'@name Annotate Height
'@desc Annotates the height of each selected shape in centimeters with dimension lines.
'@author Xiaowan Briefing
'@icon mso:SizeToControlHeight

Option Explicit
Option Base 0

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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAARwSURBVFhHYxi0gF/NlyfSWk
'@thumb+ 4gICBAydXVVTQqKsrI2dmZLzo62jAwMFAiKChILiwsTNvOzo4/NjbWGCgnFB4ergFUrwoEUkpKSsoiIiJK6BgkrqWlJQu1BjvwrF5f6duy94p3alNihIeNrq+vrzLQ4mB3d3eJmJiYIKAlGqGhoUYRERHuTk5OUn
'@thumb+ FxcaE+Pj6yQAc4eXt72y9ZsuTU5cuXf1y4cOE7OgaJr1y58irQGjaIbWjArXJ9UUDbvv8hvSf++7TsuWtfuVkbKkU0OHz48PX/eMDp06fvA5VhOsATZHn7/v/+rXv/+zZu/x/Ydfi/T/POJ87Fi02gSogBjPv377
'@thumb+ 8MtQsrOH78+G2gOmQH1DC6V28o9Af6PKj7yH+/lt3/fYAOAPGDe48D2TueuFasNoMqJgRId4BBULWcV+2m36H9p/+7V6+74lW3+Ulgx8H/HlXrznvVbXkXMeXSf9eyFZugygkB0h1gGFKhDAp274atlzV9C5XdK1
'@thumb+ efDJ984b9d1oxKm6wZ7kFdR/67la/YD1VOCJDuAIuEdh238pXnDOO6lEB896q1V8Inn//vVDC/FcR3KlyQ7Vy4aAOITQQg3QEmMW1Cav758lAuo3vVGrADHPPmt0PFGDS981SgTEKAnESIClyr1t2KnHXrv23eYr
'@thumb+ gDSABkpAFDQxYdHR1FGRkZUGmlbBpWMdk2tXeTvmdKFqz00tTUFIcqJwRIdwDI8g0bNny4dOkSuLS6cfXSi1tXLjy5duXiWxD/6tWrP2bMmLEOqpwQIN0B0tLSykBL/kDlsYJtQABVTgiQ7gBQ0IN8CpXHCjZt2r
'@thumb+ QZqpwQGHXAEHQAKBFev463Bv2/devWXVDlhADpDgC1UFatWnUVWE/fAUmeO3383LmTR86cOXX8Moh/9uzZu1OmTJkFVU4IkO4AKGAFYpAgu15US79N/qL1ss55cTAxIGYBYmIA2Q6AA4/qdfdi5tz971iwqAcqRA
'@thumb+ og3QGG0S0S5lFNRlAu1srIKLreHMokBEh3gGVSt7ZH5dqH1hnTwJbAHVCwoBnEdy5Z2u5cvGQ3iE0EICMEwA2SPaBm2HOT8HpL9ypQg+T8f9vs6fWO+fMSQyecAbaIlu+FKicESHeAXkiVFLBJ9il0wun/XnWbnn
'@thumb+ rXb3kNag8Cxe75NGz7CWoduZauWAlVTgiQlwiBURDu27L7R1D3UWCjdBe4VezfthfYKAU2zxu2X3QpXUr7BolLxeoI39Y9P0BNc9+m7f+DgY4BRssl25xZClAlxADyHQACrpWrwCERBox336ZdZywKV0pBpYgGBw
'@thumb+ 8evAO1Cys4derUE6Ay7A4AAdfyVfHejbt2uETn+3o7mukB+38qfn5+Iba2thJAOtjFxUUD2AUzAnbHPCwsLKSAXbUIIC0H5DsB+4j28+bN2wwsPcGlKjoGiS9atAiUoEEFH36QCiz9gBYJADunXKAOKdAB7CDa3t
'@thumb+ 6eOyQkhA/IFgWJAdlS5ubmHEAHCIM6qUCtoFIT5ENcmLDl9AEMDADvUAjT9afosAAAAABJRU5ErkJggg==
