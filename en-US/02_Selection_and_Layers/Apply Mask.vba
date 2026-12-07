'@id apply-mask
'@name Apply Mask
'@desc Select one or more shapes. [Click] Add a solid color mask to the selected shapes. [Shift+Click] Add a gradient mask to the selected shapes. [Note] Covers the full slide if no shapes are selected.
'@author Xiaowan Briefing
'@icon mso:GradientGallery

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

Sub bt_Mask()
    On Error GoTo hexit
    Dim oSld As Object
    Dim oShp As shape
    Dim bShp As shape
    Dim sWidth, sHeight As Double
    
    If isShiftPressed Then
        bt_Mask_Gradient
        Exit Sub
    End If
    
    With ActivePresentation.PageSetup
        sWidth = .slideWidth
        sHeight = .slideHeight
    End With
    
    Set oSld = ActiveWindow.View.slide
    
    '单色遮罩
    If ActiveWindow.Selection.Type = ppSelectionShapes Then
        For Each oShp In ActiveWindow.Selection.ShapeRange
            With oShp
                If .Type = 1 Or .Type = 5 Then
                    '不规则图形
                    With oShp.Duplicate
                        .name = .name & "-mask"
                        .left = oShp.left
                        .top = oShp.top
                        .Fill.Visible = msoTrue
                        .Fill.Solid
                        .Fill.foreColor.RGB = RGB(0, 0, 0)
                        .Fill.transparency = 0.2
                        .line.Visible = msoFalse
                        .TextFrame.TextRange.Text = ""
                        .Shadow.Visible = False
                        While .ZOrderPosition > oShp.ZOrderPosition + 1
                            .ZOrder msoSendBackward
                        Wend
                        Call .Tags.add("Sel", "Y")
                    End With
                Else
                    Set bShp = oSld.Shapes.AddShape(msoShapeRectangle, .left, .top, .width, .height)
                    With bShp
                        .name = oShp.name & "-mask"
                        .Fill.Visible = msoTrue
                        .Fill.Solid
                        .Fill.foreColor.RGB = RGB(0, 0, 0)
                        .Fill.transparency = 0.2
                        .line.Visible = msoFalse
                        While .ZOrderPosition > oShp.ZOrderPosition + 1
                            .ZOrder msoSendBackward
                        Wend
                        Call .Tags.add("Sel", "Y")
                    End With
                End If
            End With
        Next
        
        ' 取消选择
        ActiveWindow.Selection.Unselect
        For Each oShp In oSld.Shapes
            If Len(oShp.Tags("Sel")) = 0 Then
                oShp.Tags.Delete ("Sel")
            Else
                oShp.Select (msoFalse)
                oShp.Tags.Delete ("Sel")
            End If
        Next
        
        Application.CommandBars.ExecuteMso "ShapeFillMoreGradientsDialog"
    Else
        '全屏遮罩
        With oSld.Shapes.AddShape(msoShapeRectangle, 0, 0, sWidth, sHeight)
            .Fill.Visible = msoTrue
            .Fill.foreColor.RGB = RGB(0, 0, 0)
            .Fill.transparency = 0.2
            .Fill.Solid
            .line.Visible = msoFalse
            .Select msoTrue
        End With
        Application.CommandBars.ExecuteMso "ShapeFillMoreGradientsDialog"
    End If
    Exit Sub
hexit:     WriteLog "bt_Mask", Err.Number, Err.Description
End Sub

Public Sub bt_Mask_Gradient()
    On Error GoTo hexit
    Dim oSld As Object
    Dim oShp As shape
    Dim bShp As shape
    Dim sWidth, sHeight As Long
    
    With ActivePresentation.PageSetup
        sWidth = .slideWidth
        sHeight = .slideHeight
    End With
    
    Set oSld = ActiveWindow.View.slide
    
    Select Case ActiveWindow.Selection.Type
        Case 2, 3    'ppSelectionShapes
            For Each oShp In ActiveWindow.Selection.ShapeRange
                With oShp
                    If oShp.Type = 1 Or oShp.Type = 5 Then
                        '不规则图形
                        With oShp.Duplicate
                            .name = .name & "-Gradient-mask"
                            .left = oShp.left
                            .top = oShp.top
                            .TextFrame.TextRange.Text = ""
                            .Shadow.Visible = False
                            .Fill.Solid
                            .Fill.Visible = msoTrue
                            .line.Visible = msoFalse
                            
                            .Fill.foreColor.RGB = RGB(0, 0, 0)
                            .Fill.backColor.RGB = RGB(0, 0, 0)
                            .Fill.TwoColorGradient msoGradientHorizontal, 1
                            .Fill.GradientAngle = 0
                            .Fill.GradientStops(2).Position = 1
                            .Fill.GradientStops(2).Color = RGB(0, 0, 0)
                            .Fill.GradientStops(2).transparency = 1
                            
                            While .ZOrderPosition > oShp.ZOrderPosition + 1
                                .ZOrder msoSendBackward
                            Wend
                            Call .Tags.add("Sel", "Y")
                        End With
                        
                    Else
                        Set bShp = oSld.Shapes.AddShape(msoShapeRectangle, .left, .top, .width, .height)
                        With bShp
                            .name = oShp.name & "-Gradient-mask"
                            .line.Visible = msoFalse
                            .Fill.foreColor.RGB = RGB(0, 0, 0)
                            .Fill.backColor.RGB = RGB(0, 0, 0)
                            .Fill.TwoColorGradient msoGradientHorizontal, 1
                            .Fill.GradientAngle = 0
                            .Fill.GradientStops(2).Position = 1
                            .Fill.GradientStops(2).Color = RGB(0, 0, 0)
                            .Fill.GradientStops(2).transparency = 1
                            While .ZOrderPosition > oShp.ZOrderPosition + 1
                                .ZOrder msoSendBackward
                            Wend
                            Call .Tags.add("Sel", "Y")
                        End With
                    End If
                End With
            Next
            
            ' 取消选择
            ActiveWindow.Selection.Unselect
            
            For Each oShp In oSld.Shapes
                If Len(oShp.Tags("Sel")) = 0 Then
                    oShp.Tags.Delete ("Sel")
                Else
                    oShp.Select (msoFalse)
                    oShp.Tags.Delete ("Sel")
                End If
            Next
            
        Case Else
            Set bShp = oSld.Shapes.AddShape(msoShapeRectangle, 0, 0, sWidth, sHeight)
            With bShp
                With .line
                    .foreColor.RGB = RGB(122, 122, 122)
                    .style = msoLineSingle
                    .Visible = msoFalse
                    .transparency = 0
                    .Weight = 0
                End With
                With .Fill
                    .foreColor.RGB = RGB(0, 0, 0)
                    .backColor.RGB = RGB(0, 0, 0)
                    .TwoColorGradient msoGradientHorizontal, 1
                    .GradientAngle = 0
                    .GradientStops(2).Position = 1
                    .GradientStops(2).Color = RGB(0, 0, 0)
                    .GradientStops(2).transparency = 1
                End With
                .Select msoTrue
            End With
    End Select
    Application.CommandBars.ExecuteMso "ShapeFillMoreGradientsDialog"
    Exit Sub
hexit:     WriteLog "bt_Mask_Gradient", Err.Number, Err.Description
End Sub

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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAOTSURBVFhHzZdJS1xBFIXfMr
'@thumb+ /BhSsRBGNCIoj+DX+B23baOuM8j4goou3Q0WiEBkEQBUEUB1Sc5wEHnNvZDnRWJ+9UuszTejaSVJM0XC687uY7dU/VrfuM/+ITHx/vSElJ+ZacnPwlKSnJNvidDLvvA4XD4XiKxMTErwkJCc6IiIhQP94wzIfura
'@thumb+ 0tnJyc4PDw8NU4ODjA/v4+9vb2sLu7i+3tbfB/GxsbWF9fx+rqKpaXl7G4uIj5+XnMzc1hZmYG09PTmJiYwPj4OKamplBdXY3IyMhPfrxhUCXhPp8Pj4+PSjw8POD+/h53d3e4ubnB1dUVLi8vcX5+jrOzMxwfH+
'@thumb+ Po6OhJHIVR1NramhC0sLDwJIa5trbWGxYW9sGP/yWAKySMAGtcX18LoMfjwcXFhQBSrISyKoTu7Oxgc3NTVGJlZQVLS0uiCrOzs6ICk5OTogLMVVVVbxNgBz89Pf0j+NjYGEZHR4WINwvQuXLCR0ZGRK6oqAgs4G
'@thumb+ /LTp/t4MPDwyKXl5d7zVNgL0Cn57LsEj44OIihoSGUlZXZC+Bu1+25FT4wMCCyIoDNRQrQ7bkV3t/fL3JJSYkqgIDb21vtnlvhbrdbZFsBbCLcgLo9t8L7+vpELioqUvcAIfRft+dWeG9vr8iFhYXeqKio5wLY29
'@thumb+ ledXsu4T09Peju7ha5oKBAFcD+Tf91ey5X3tXVBZfLJXJ+fr4qgLca/ddddq5Ywjs6OtDZ2Ym8vDxVAG8vlj9Y8Pb2djidTrS1tdkLIIzl1+m5Fd7a2orm5ma0tLQgJydHFcBhgkdRt+dy5YQ3NTWJTAHR0dHPBX
'@thumb+ BwYPl1l12unPCGhgY0NjYiOztbFcAxiichmPD6+nqRs7KyVAEEciPq9twKr6urEzkzM1MVQJ85w+n2XMLNORA1NTVCREZGhiqAAyP3QTDKLuGVlZViIlYEcF4nlNNrMOHmJCRyenq6KoBzO0uv0/OX8NLSUs6DSE
'@thumb+ tLUwUQShve6jkvFsLZXu08p9cv4cXFxZyGhIC4uLjfAvi6xJXbVYAzXKAKsLezvbLDUQTPuVUEPZciCGcFTAt+xMbGfvTjDYPvauaPfXxj4cxu/sHL0ZnTK+c3BqcYcwVeDhO8z3ml8lZjX2fk5uZ62WAYPOc8ag
'@thumb+ xuOHrOVTPMZ99TU1M9MTEx7/14wzCnk9Dw8PDPnNVlcGKxC/bw14K+BgqWnSsnPCQk5J0f/y8/hvETq8d6gnX0BBcAAAAASUVORK5CYII=
