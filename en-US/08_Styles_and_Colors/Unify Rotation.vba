'@id unify-rotation
'@name Unify Rotation
'@desc Select multiple shapes. [Click] Match the rotation angle of the last selected shape.
'@author Xiaowan Briefing
'@icon mso:ObjectRotateFree

Option Explicit
Option Base 0

#If VBA7 Then
    Private Declare PtrSafe Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
#Else
    Private Declare Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
#End If

Private Const VK_SHIFT As Long = &H10
Private Const VK_CONTROL As Long = &H11
Private Const VK_MENU As Long = &H12

Public Sub Run_bt_UniformAngle()
    mu_Uniform "bt_UniformAngle"
End Sub

Sub mu_Uniform(controlTag As String)
    On Error GoTo hexit
    Dim oShp As shape
    Dim owidth As Double
    Dim oheight As Double
    Dim oAngle As Double
    Dim oCount As Integer
    Dim i As Long
    Dim pi As Double
    Dim oRatio As Boolean
    Dim oAdjustments As Double
    
    If isShiftPressed Then: oRatio = True
    pi = 3.14159265358979
    
    '设置标准尺寸
    If ActiveWindow.Selection.Type = ppSelectionNone Then Exit Sub
    
    oCount = ActiveWindow.Selection.ShapeRange.count
    With ActiveWindow.Selection.ShapeRange(oCount)
        owidth = .width
        oheight = .height
    End With
    
    
    
    Select Case controlTag
    
        '统一渐变/填充
        Case "bt_UniformShapeFill"
            
            Dim oShpR As ShapeRange
            Set oShp = ActiveWindow.Selection.ShapeRange(oCount)
            With oShp
                For i = oCount - 1 To 1 Step -1
                    PasteStyleFill oShp, ActiveWindow.Selection.ShapeRange(i)
                Next
            End With
    
    
        Case "bt_UniformSize"
            Unite_Size "Unify Size", owidth, oheight, oRatio
            
        Case "bt_UniformWidth"
            Unite_Size "Unify Width", owidth, oheight, oRatio
            
        Case "bt_UniformHeight"
            Unite_Size "Unify Height", owidth, oheight, oRatio
            
        Case "bt_Uniform4x3"
            Unite_Size "4:3", owidth, oheight, oRatio
            
        Case "bt_Uniform16x9"
            Unite_Size "16:9", owidth, oheight, oRatio
            
        Case "bt_Uniform9x16"
            Unite_Size "9:16", owidth, oheight, oRatio
            
        Case "bt_Uniform1x1"
            Unite_Size "1:1", owidth, oheight, oRatio
            
        Case "bt_UniformAngle"
            With ActiveWindow.Selection.ShapeRange(oCount)
                If .Type = 9 Or .AutoShapeType = -2 Then
                    If MsgBox("Yes = Overline, No = Underline", vbYesNo) = vbYes Then
                        oAngle = 360 - Atn(.height / .width) * (180 / pi)
                    Else
                        oAngle = Atn(.height / .width) * (180 / pi)
                    End If
                Else
                    'If .Type = 1 Then oAngle = .Rotation
                    oAngle = .Rotation
                End If
                For i = ActiveWindow.Selection.ShapeRange.count - 1 To 1 Step -1
                    With ActiveWindow.Selection.ShapeRange(i)
                        .Rotation = oAngle
                    End With
                Next
            End With
            
        Case "bt_Uniform_Shape_Round"
            Set oShp = ActiveWindow.Selection.ShapeRange(oCount)
            
            With ActiveWindow.Selection.ShapeRange(oCount)

                If .Type = 1 Or .Type = 13 Then
                    If .AutoShapeType = 5 Then
                        If .width > .height Then
                            oAdjustments = .Adjustments(1) * .height
                        Else
                            oAdjustments = .Adjustments(1) * .width
                        End If
                    End If
                End If
            End With
            
            
            For i = ActiveWindow.Selection.ShapeRange.count - 1 To 1 Step -1
                With ActiveWindow.Selection.ShapeRange(i)
                    '圆角
                    If .Type = 1 Or .Type = 13 Then
                        If .AutoShapeType = 5 Then
                            .Adjustments(1) = getShapeRound(.width, .height, oAdjustments)
                        End If
                    End If
                End With
            Next
            

 
    End Select
    Exit Sub
hexit: WriteLog "mu_Uniform", Err.Number, Err.Description
End Sub

Private Function PasteStyleFill(ShpA As shape, ShpB As shape)
    'On Error GoTo hexit
    Dim i As Long
    'MsgBox ShpA.name & "  " & ShpB.name
    With ShpA
        '形状填充
        If .Fill.Visible Then
            ' 有渐变
            If F_HasGradient(ShpA) Then
            Else
                If .Fill.foreColor.Type = 2 Then
                    ShpB.Fill.foreColor.ObjectThemeColor = .Fill.foreColor.ObjectThemeColor
                    ShpB.Fill.foreColor.brightness = .Fill.foreColor.brightness
                Else
                    ShpB.Fill.foreColor.RGB = .Fill.foreColor.RGB
                End If
            End If
        End If
    End With
    Exit Function
hexit:     WriteLog "PasteStyleFill", Err.Number, Err.Description
End Function

Function Unite_Size(ByVal oType As String, ByVal owidth As Double, _
        ByVal oheight As Double, _
        ByVal oRatio As Boolean) _
        As Boolean
    On Error GoTo hexit
    Dim i As Integer
    Dim oShp As shape
    Dim oSld As slide
    
    For i = ActiveWindow.Selection.ShapeRange.count To 1 Step -1
        With ActiveWindow.Selection.ShapeRange(i)
            .LockAspectRatio = oRatio
            Select Case oType
                Case "Unify Size"
                    .width = owidth
                    .height = oheight
                Case "Unify Width": .width = owidth
                Case "Unify Height": .height = oheight
                Case "4:3": .height = .width / (4 / 3)
                Case "16:9": .height = .width / (16 / 9)
                Case "9:16": .height = .width / (9 / 16)
                Case "1:1": .height = .width
            End Select
            If .Type = msoPicture Then
                '.Tags.Add "Size", "y"
            End If
        End With
    Next
    
    Exit Function
    'ActiveWindow.Selection.Unselect
    For Each oShp In ActiveWindow.Selection.SlideRange(1).Shapes
        With oShp
            If oShp.Tags("Size") = "y" Then
                'oShp.Select msoTrue
                If .Type = msoPicture Then Application.CommandBars.ExecuteMso "PictureFillCrop"
                oShp.Tags.Delete "Size"
            End If
        End With
    Next
    'ActiveWindow.Selection.Unselect
    Exit Function
hexit: WriteLog "Unite_Size", Err.Number, Err.Description
End Function

Public Function getShapeRound(owidth As Double, oheight As Double, oAdjustments As Double) As Double
    Dim Rounded_Rruler As Double
    Dim LastNumber As Double
    If owidth > oheight Then
        Rounded_Rruler = oheight
    Else
        Rounded_Rruler = owidth
    End If
    LastNumber = oAdjustments / Rounded_Rruler
    If LastNumber < 0 Then LastNumber = 0
    getShapeRound = LastNumber
End Function

Public Function F_HasGradient(shp As shape) As Boolean
    Dim GradientStopCount As Long
    On Error Resume Next
    GradientStopCount = shp.Fill.GradientStops.count
    On Error GoTo 0
    If GradientStopCount <> 0 Then
        F_HasGradient = True
    Else
        F_HasGradient = False
    End If
End Function

Private Function isShiftPressed() As Boolean
    isShiftPressed = ((GetKeyState(VK_SHIFT) And &H8000) <> 0)
End Function

Private Function isCtrlPressed() As Boolean
    isCtrlPressed = ((GetKeyState(VK_CONTROL) And &H8000) <> 0)
End Function

Private Function IsAltPressed() As Boolean
    IsAltPressed = ((GetKeyState(VK_MENU) And &H8000) <> 0)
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAASUSURBVFhH1ZdrSN11GMe1tZ
'@thumb+ s5R2GxnHY6Lk3rmFiYUzluvTDJORTU8JZ5vx3v9+vxeHeKowjqhTCIrQttMKIXURbRm9ENWosRrUj2IiykjUTXNs84fZ7jo3hQ2zzHBvvCj/P3931+z/3//P563bMIDQ19tLCw8KTFYjlTVlbWnJOTs0epu4OgoK
'@thumb+ DHa2pqfpuYmHD09/fbe3p6Xs/Ly3tI6bsGv/r6+mN9fX0LLEd3d/fJ8vLyAOW2HmFhYdtzc3OjWJlEW5WdnW0h/QNWq3V6cHBQMiFOfFhSUhKiR7YG8fHx/tXV1UUoP42xi6T7b5vN5hgYGHBI5Owt9vb2Op9lD7
'@thumb+ kvKioqYvS4ZyDFye3t7VMonx8aGnKMjIw41+jo6MqS6HHgFo7ZJQvCd3V1nUpJSdmtajaPgICAXa2trS1E+qcYXl5EO886j8Epfj/iV9aPrEUxLs7gyFe8HYdUlVvYgXFs266LQlkYm0Pxew0NDa+AsPT09F0imJ
'@thumb+ iY+DD775ChWyJH+qcwbnJqcRekvBzj86JQakp0P+FQPk34gIo44ePj419bW3sc4zdEDkfOVFZWGpV2D3T38yi6JOkWBzD+bVtbm1npFRgMhseYAxfHx8edTnJmsrS0dJ/S7iEwMHAn0b+1bJy0T2P8BaVdEBwcHI
'@thumb+ jBs3V1dZ9UVVVZi4uLH1RqPXhnZmZGMi3/OztFRUUHiWRGHKAENzDeppTbyMrKiuBNGieYX5qbm1/T7XXh3dnZ2SyRa/TfM1D2K+c20GmRt2NsbEzK+TVDbH2dvr6+e2m008PDw86JhrcTSnkEsnqYYC7LbOD3j4
'@thumb+ KCghSlXCE1bWlp+UEcIP03eX5ZKY+QlJTkj+HP1AE7N2iNUq4IDw8/QNQzKniNXjiolMdA3wcyMaW3yIBNt12BA08Q9aw4QK0WeBueVcpjkNF3xQHJLhkY1G1XmEwmIw44a8WBax0dHYeV8ghms3kbAZ0VB2Re0B
'@thumb+ NdSrmCD4x9OHBOe8De1NRUqpRHSE1NNVCCc1rafyhBsVJrsJvXflLqJJ5SglPsbVui3AeD6iiG/9LSTufn56+ZqivAgVeJ3tksCF/mUnlOKXdxP5fTmzJXJLM09qf0gK9ya5GWlhbCgfPLs4A7/URGRsZ2pTeNxs
'@thumb+ bGI0Q/Kw4Q2CIXV6NSG4Pat3K72fXQPF43KLUpoOdpqb3okYwSzDfcB0FKb4zk5OQASZUcksOUYpbDTXTzThW5LWjmKIxPSS9pIHPcB3lK3x40jhkFP69yYoGZPklPREHftyS1FnIjMszKCODCKuPS0MeYiDtU7M
'@thumb+ 6AsaMoWvkukJ5A2a8oO0E0+dwbMcyKJ1kRfCW9RL2t9M+XUjaRl3M830T+jYSEhL2qdnMgE4fIxOfytSuNKUolMv6+Tlbky/gKv1fFKMvpqMiILPu/U7qO2NjYjbv+TsCbsZ+GIhk9F5YdkSXv9eq17CByVynX+3
'@thumb+ yWv6gqtga8jibSWU7K32ZefEcJZlhzrCusS+x9TAn6xbDRaPz//k/08/PbExkZaYiOjn4qLi7umZiYmAieQzD6CLT3ktQ9Ay+vfwH0qLH9/+m7CAAAAABJRU5ErkJggg==
