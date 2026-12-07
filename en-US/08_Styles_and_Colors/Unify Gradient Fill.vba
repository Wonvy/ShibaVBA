'@id unify-gradient-fill
'@name Unify Gradient Fill
'@desc Unify the gradient fill of selected shapes to match the reference shape.
'@author Xiaowan Briefing
'@icon paint-bucket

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

Public Sub Run_bt_UniformShapeFill()
    mu_Uniform "bt_UniformShapeFill"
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAGAAAABgCAYAAADimHc4AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAr6SURBVHhe7Z1tbBxHGcf3Wd
'@thumb+ 8FxwS7SRwTmnsJUUhsNxKRSGliBzmRUhGkUAF1qgYo6ocikCgiEUKkIFSqFPH2AVBBfKgQVHxwUFO1CKq0vCi14pdCAwqo+KUEJee7KC92UG2aNM2dd3ie9bPO2Xe3O7Mvd7v2/ST7ZsZne+//n31mdnZmFjSPpN
'@thumb+ u7dxqg7ae00IyzudHhF8wf1JHCvQE9PbHklfxJANjHJRZnAGIfz4z0X+Z8HRt0flUmdaXwVBnxiR2GKJxKdO7czPk6Nrg7A6j2X83/DzRo5JIShBCXdUPszbwxPMZFdcrgyoDk1q4doMNrnK2Inyas6+xZ1WQUtm
'@thumb+ FD03ijIXZmcqT/Lf5RpHEVggoifoGTtmCIWi8a9D+mt+xq5yJXJNp3PbhS5M8L0IaFrp1qFPnJZEfXF/nHkcaVAZfe6J8SmiZbqxOGDqfcmpDs6P62Dnof2tnKRXjaQiN+/TzV0fVdLoosrhthHcQhjDFSYYDOBD
'@thumb+ cmoMA/whj5OGfLAEfpPZyJJK4NyIwMnRU6fAxNKHCRLaomzAkLhzlrAxyOsgkN/OqKmcnsRMvaxCgmP4UKO5qJJqzCON67ek3ixelruSkuLkFefAvY2bIuecf0XZv+rGUyBhdGAs9XwkRq665eVLcPv2JcZItd70
'@thumb+ hd/Ntgu3Qi2xY7pPX3S52VYcAXAwg/TPAivkXUTPDNAMKLCX6IbxElE3w1gHBjArYNL2Hy4bkSf4iKCb4bQKiaEBRRMMFTL6gS2MMZUekdyUKCgib+gPVmJxfZgrWrs/m60Tlz16bnw9o7CsQAwm8TrNo8fWbgJH
'@thumb+ U5l4oJgRlA+GjCcRT/M1YomZ7KvqxqQst1YwteJ/w2bCYEagDh1QSu+fPiW6iagGwL45kQuAHEvAkAD3CRFEITv8+2xQ9WakTdnAlhM8G3BtIRHbo5JY/QdqQv3bK9szYxOnQE3/hjzjqCJvQmrxb66KYSF9WUqp
'@thumb+ wBbi+y5seO1t753PS1i29ycQlRPhMCN8DrFe6cCfr+1W2bnpuezFQc/o6qCYEa4NfwAorVKjTjwLvaNj1zYzJzi4tLiKIJgRng59gOQSbEhbEGRX6Ri8oSNRMCaYT9Fn8eEL2csiVKDbPvBqiKT/18Qxh0e1NivO
'@thumb+ b2fWEnomKCrwa4EZ+GF3Jjw8fRAEcThNDOclIKNyakrhae5mxV8K0NcCv+/PACXqw1t6VOgRAPYNdnhfmmRQCIr2GM/ydnpVBtE5Dt9H76Pc4Hii8GeBXfgu4xowmnQRP34d9r4mITIcST2bGhn3BWCXUT+B5zFU
'@thumb+ zAs84bfolfzIbNH07o8dgB/LsfwuxF3dBeyYwPvjL3U/eoHiuFr7kwFhzuDcDGiibo4l+QnqEmI37QhM0EdyHInJxb6APQPscljoRBfCJs4UjdAEt87DFwiSNhEd8iTCaoGbAExLcIiwnyBiwh8S3CYIK0AammxC
'@thumb+ 9Q/E9z1pGwi29RaxOkDOCeQ6R6OyrU0gRHA4Lo54eRWplga8ByEd/CjQnNranpmansq1ygTEUDlpv4Fqom4LXQfi8mlDVguYpv4caEltbkRfy9v3ORNCXD0ctdfAvVoWyhwZc4qcSCsaBke/dRdFN64dtSFb+YVE
'@thumb+ d3H748OJezB1bEVmf+0V9x9kY55g1Ibu16GHT4JWcdWQ7iJzu7d4MhTmKMWcVFFRFCvJkdG1rNWWnMEJTu7FmPVmDokaMufhkA/sQpJUwDDKPwQwDARseZuviloCZjOsS+zFkl4H1belpjDfms3b4PFnXxS2Hx97
'@thumb+ rdHQZS7d2PYvh5ivN1FPAqPqELEB/ldB01cl7FJ7ANgG2criOJubBw1rjXj02pdOyHbuR0HQmKl9ZykSd8nZi11PFbfEIXmrjJ6To2BCE+oYOAHKfrVCAo8QnsBanNt1xuBCk+AbQd2NyOVFK8jodUcZuZ8AO03i
'@thumb+ wxl3YmaPEJSKd7GkVTPotJx6nfflx41ArlK9wqiE/omUz/TaHBzzhvC3ZZ22lPUHPwLkKEVXzC7IbqN2Lfw+p9zixxIGomhFl8wjSAzgIU9iH873Kb8EXEhLCLT6CWt6n2SGCQqH4W/DRTMCs+oio+VUIh8l9HKf
'@thumb+ ehII2o6ACsiB2RvTO2wACCD/wUHrjchkshNEFZfDzzaQfI7MjgAJdIkd56z0ahx05jcnHPKgdCO5gZG3ScKVEyFGEehMR6LYuwhaNqiU8IvYFu4Zbr1iYMTTxPPUzOV6TsWNDE+PCJKJpQTfFpFQ9+8j2cLQEA1s
'@thumb+ 823TKfq2BHxcG4qJlQTfGJuSVU9oDQ7+dkRSoaQETFhGqLbyLgC5yyQRxIf7DH9l67rQFE2E2ohfg0fAOgbedsRWiig/FO/qucLQvqJYfydpRV6B3VQnyaxBBvyI+idHKr9rHigq7dTXttc8kCHM8Ai7CdCTUJO0
'@thumb+ hcp5X08lsmUIUVBjxLD6DgkgVIG0CExYRaiZ9s7z6MH+oTnJUHtM0rRfktEKRWyBSjugkfmmDu9eO04ZIstRI/3dm1HcNqH2iuN6Pd1rwueWVmKnuG8ybSbcBiatEmqIpPYzuaDge9ik/ho1EUXqMzmotcQbd/8Z
'@thumb+ juzo0Nv85FaiGomGqHIzfi08CaV/GJlTR106P4xNyjV/Rf04pTLlIPQcW4DUfNbRtenpnM/ZeLHXErvh+jmumt3Xuwmv6Us57B7uv65uuGwFBk7n3hOgQV42Xbei6qSC3Fp5qaulIYRZVkHkp3HL/+hV/HzJwdGD
'@thumb+ VmC4X3Xzz315zrEFSMcjiSfJ5MonP3/pqJjyQv5z8rJb7Qzr0Nsc9PjA4+iQdBW/HbgxVVj8W+QklfDCDcmCAa4DTVcC5aQKq96xHdMH5XK/EJPMZvcrIy+Hnxfx+yHiyXN+IP4YvMVJ9HqHH31AYsRn2faGiiHb
'@thumb+ Ka1yYvzVzLmleKNITbcueGY/j7P5D7G8GIT91OPL5vcLYyAI9nx4Yo/Ji8dS1zo6U1/W88c2x3FUBzG+Ni9rwvbcBi3DzAgUTE99/ExB00hsLFjgQhPiG1Xg5Dz8R7Yx3l1kukOrrpXoHTU0GO+xaCilENRwSFJK
'@thumb+ wNG8MgPoHHcg8nK4L//zuVFqvArPF9TlYEf39PIAYQbkxQIUjxCeE02omf62ZD/ATnSuDjWnDVuxiqdIEZQFgm+D0BOGjxZRAAOecnujrPMgnUAMI0AeBeVM3zOBBBQxpCN5RnL6iCIch+CqYQjvd7ZQjcAIKGA2
'@thumb+ hAzKsJ1nhSbuRVqUlkHrH9HxQ+KnWhCRpyweN12urAnwsxGUwThLYXk/MDUYocr+b0FwxzziYL7emy4/x4BW0u/XVeeXo5kG6oLbT12ZXCo9jFo1t1MjOVsSGDxyZGB1wthHYLXYXrAq/CHcBafkFoxpF3YIV5fE
'@thumb+ 1afrNhaLTuutzz9hfzreobUESqY/c+rGr3CxAJrC0b8cOsothLHwrLx7Dx/k2uaOi2qtA40NXCeUxJT2dXxYDZD9TUgLCTMp/YDUc56y9Ce2FibPCTVWsDogjciD+BL/6fgdgZAVEwd+OtG2ADzRqnZxv4vpAR4I
'@thumb+ nM+F8uUNLXwbilyMxU7mrLuuQ1bKMcZ8LJYe5FPf+c/LoBEtCN9Pe0JsaxwdyPtbfssw3kKN0IvN4IK5Do3LkZjIZnZWbFFUNDJ9joPpYdH/oVF81TPwMUoPvYq9+96RktPjuO2TVYfx22eRBTQsAx/e34oYn/DJ
'@thumb+ QdmKufAR7gBRq9KPRalNKc7YHXMAX8/jes9QPO1zCa9n/GHA4l3F1BaAAAAABJRU5ErkJggg==
