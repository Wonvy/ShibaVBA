'@id annotate-diameter
'@name Annotate Diameter
'@desc Annotates the diameter of each selected shape in centimeters with dimension lines.
'@author Xiaowan Briefing
'@icon mso:FlyoutAnchorJotRecord

Option Explicit
Option Base 0

Sub bt_Mark_Diameter()
    On Error GoTo hexit
    Dim oSld As slide
    Dim oShp As shape
    Dim sText_A As shape
    Dim sLine_A1 As shape
    Dim sLine_A2 As shape
    Dim oOffset As Double
    
    If ActiveWindow.Selection.Type = ppSelectionNone Then Exit Sub
    Set oSld = ActiveWindow.Selection.SlideRange(1)
    
    For Each oShp In ActiveWindow.Selection.ShapeRange
        With oShp
            ' 文字
            Set sText_A = oSld.Shapes.AddTextbox(msoTextOrientationHorizontal, .left, .top, .width, 16)
            Call ShapeText_Set(sText_A)
            With sText_A
                .TextFrame.TextRange.Text = ConvertPointToCm(oShp.width) & " cm"
                .left = oShp.left + oShp.width / 2 - .width / 2
                .top = oShp.top + oShp.height / 2 - .height / 2
            End With
            
            ' 连接线
            Set sLine_A1 = oSld.Shapes.AddLine(.left, sText_A.top + sText_A.height / 2, .left + .width, sText_A.top + sText_A.height / 2)
            Call LineStyle_Set(sLine_A1, 2)
            Call sLine_A1.ConnectorFormat.BeginConnect(sText_A, 4)
            Set sLine_A2 = oSld.Shapes.AddLine(.left, sText_A.top + sText_A.height / 2, .left + .width, sText_A.top + sText_A.height / 2)
            Call LineStyle_Set(sLine_A2, 1)
            Call sLine_A2.ConnectorFormat.EndConnect(sText_A, 2)
            
        End With
    Next
    Exit Sub
hexit:     WriteLog "bt_Mark_Diameter", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAJRSURBVFhHYxgFo2AUDElQaK
'@thumb+ ik3Gytbt9iq+HVaq3hUm+hbOiswMsHlaYdWOKlp3810aH1Urzj8Qtxjh8vJTj+vxDn8P1CvMPtK/GOy49H2YYBlXFBVFMZbAwwi7gY73D5fprb/wfpbv/vpLr+vw3EIPoeUOxhuvv/m8kunw5F2kyb5aEjDdVGHb
'@thumb+ Ah0Dz8ZpLz00cZ7v9vpbj+v5HsghWDHHIP6KBzMXYLrcW5RKDaKQPLPIwNLsQ7XgVZDvQhVouR8d1UNyDt/PdQuE0t1AjygS0DA/OlBKdOUJDfSsFuITb8ABgS15Ocb+8KMNeAGkUeKDVXVLkY73gK5ABsFuHCoH
'@thumb+ RxI8nl59YgyzyoUeSBVitth/PxDp/ABmKxCBe+CQwtUChsDTSfAzWKPNBmp+kJjAKIj7BYhA8/zfT4vznQfD3UKPIAqJABhsAPkkMAiB8DEy3QASugRpEHmmw0jC7GOd4DZS9sFuHCoKwKSrRbgizaoUaRByJ15A
'@thumb+ SuJjiuegQsZLBZhAuDsiIwF7zbFWTuCTWKfHAsyi4SmK+/ERsKN4G+B5WKl+IcN86xVOOBGkM+sOTn5zkUYTP9HtBXkEIGu8UgDAp2UNwDE+7taU66NlAjKAez7HSkz8Q6LANa8hdUF4ASJSirgSwFJThQnIMc9x
'@thumb+ BYXlxOcLoLdHAwVCv1QKCiuOjBCOvq64lON24mO38HOQSU1UA+vg10DNAhr4GV1dqpLtp2UC20AaDiFVTCbQEWMluCzDaAstpWYGrfFWTl2a2jQ5uqeBSMglEwjAEDAwC+5BbMZx+MXgAAAABJRU5ErkJggg==
