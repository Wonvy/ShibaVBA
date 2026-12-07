'@id annotate-left-margin
'@name Annotate Left Margin
'@desc Annotates the left margin distance from the selected shape to the left edge of the slide in centimeters.
'@author Xiaowan Briefing
'@icon mso:ObjectNudgeLeft

Option Explicit
Option Base 0

Sub bt_Mark_Left()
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
            Set sLine_A1 = oSld.Shapes.AddLine(0, .top + .height / 2, .left, .top + .height / 2)
            Call LineStyle_Set(sLine_A1, 3)
            
        End With
    Next
    Exit Sub
hexit:     WriteLog "bt_Mark_Left", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAASGSURBVFhHYxgFowAEfIAgMj
'@thumb+ KyJjQ0tIxaODY2tt7b2zvAxsbGKiQkpFpRUVEbSFc4OTm52NnZuVhbW8tCrWdgyMrKWnvx4sX/t27d+n/jxg2K8M2bN8G4ubn5J9BybwsLCx1/f/9kZWVlpcDAwASgmFlQUNBEd3d3G6j1DAz5+flLvn379p+aoK
'@thumb+ +v7xrQaHaIDahAVVXVVElJSQTKZWDIzc1d8v79e6hW6oDe3t4bQKP5ITagAmAITPbw8LCGckl1wD8kjBvgcwAwDQSYm5vLQ7nEOeDfv3+fH96/P6m3vSm2p7M9sa+nMxloSVJ3d3cwMM6PQJXBAT4HuLm5JTo6Oq
'@thumb+ pBuYQdALT8y7vPP9s9K1dnGafN3G6eOfeASfqso8pRExunrj3o9enTxzNQpXCAzwHARNkMjAITKBe/A0CWfwBaHti6s8C9fvvjoJ5j/4N6jv93r9txbO6eO7W///47D1WKAoCJ8BbQaKwO0NHRsdDW1haDcnE7AB
'@thumb+ TsHz5/7wxq2VniUbf1qX/bvv8+TTv+e9Zt3bDy0K2Mf39+H4cqxQDdXV0gB3BBbEAFwcHBc4FlhD2Ui90BIMvffPreHdKys8K9duuLAKDlvs27/ns1bN+i6Jqk3VmabThj8sTUSb3dSf09nYkwPBGIuzpaU7xdnU
'@thumb+ KARvMBMScQcwAxIxCDga6uro2mpqY4lIvpgD9/fv+8fe9Bb2DL1iag5a/9W/f+923aCcQ7/vs0bn/kVrbiuG3OnGPmGXP2m2XMxort8xcddCpYcNaleMl5u8wpxySN3eGJztfXtwaYEI2gXEwH/Pj+7WN1Q1uYRc
'@thumb+ HKdQEdh/77NUMsB+HAjgP/wyae/R826RyQxoNB8kAcNe0qMOR2/lewDIQnOi8vr0xgLtCCcjEdAAz+/z9//dncvPx0klPV5kN+wBDwa9kFCYGm7YftMqc3GkY1Nyr7VzUoeFXUKXhV1qLiijr9yPZ6q5S+VpvUSe
'@thumb+ 3mMS0Nshq2ElDrGID1gIexsbEMlIs7Ef79+3djy6oz8S5Vmw9AHLH7v3f9ttPm6dPtb5/ba3nn6rlJN6+cnXXz8rlpMHz7yrlpV86fmFWam1oLNR4DAEvCaSh1AS4HgADQEZvaV55NdKnedBDkCFBO8GrYdq9iwa
'@thumb+ m6X3//rYYqwwDAbPgEaDTWbKigoGBCUl0AjJJNLUBHOFdtORTYefh/cO/J/261W98lTzrQ9frj95VA+a9QpXBA9boAaMnmkqmbY8XdSsrB8e5T08JpnZPEq+6u9ujRo51QZXBA9boABD5/en/k+oXTU25cPgOO7+
'@thumb+ uXzs08dfL47GfPnt2BKoEDqtYF5ACS64IPHz5AtVIHQB3AC7EBFWDUBXl5ecu/f/8O1Uod0N/ffwdoNA/EBlQATITzgdkQURckJibOW7hw4Y/ly5d/Wbp0KUV42bJlYFxVVfUc2DhdaWlp6QWKc1Cwg3wObJjOd3
'@thumb+ FxyQcmQkGo9QwMwIpBTlZW1piPj0+fWhjYGDX08/NzANJy9vb26qA4BwU7sBh2UFNTwxoyo2AUDABgYAAAzOprgwedOr0AAAAASUVORK5CYII=
