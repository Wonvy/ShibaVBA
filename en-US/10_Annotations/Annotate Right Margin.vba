'@id annotate-right-margin
'@name Annotate Right Margin
'@desc Annotates the right margin distance from the selected shape to the right edge of the slide in centimeters.
'@author Xiaowan Briefing
'@icon mso:ObjectNudgeRight

Option Explicit
Option Base 0

Sub bt_Mark_Right()
    On Error GoTo hexit
    Dim oSld As slide, oShp As shape
    Dim sText_A As shape, sText_B As shape
    Dim sLine_A1 As shape, sLine_A2 As shape
    Dim sLine_B1 As shape, sLine_B2 As shape
    Dim oOffset As Double
    Dim pWidth As Long, pHeight As Long
    
    oOffset = 14
    pWidth = ActivePresentation.PageSetup.slideWidth
    pHeight = ActivePresentation.PageSetup.slideHeight
    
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
            Set sLine_A1 = oSld.Shapes.AddLine( _
                .left + .width, _
                0, _
                .left + .width, _
                sText_A.top + sText_A.height / 2 _
                )
            LineStyle_Set sLine_A1, 2
            'sLine_A1.ConnectorFormat.BeginConnect sText_A, 4
            Set sLine_A2 = oSld.Shapes.AddLine(.left, sText_A.top + sText_A.height / 2, _
                .left + .width, sText_A.top + sText_A.height / 2)
            LineStyle_Set sLine_A2, 1
            'sLine_A2.ConnectorFormat.EndConnect sText_A, 2
        End With
    Next
    Exit Sub
hexit:     WriteLog "bt_Mark_Right", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAASNSURBVFhH7ZZtTFNnFMfvly
'@thumb+ VmH/gwls0RBEcGCQMEi1jeBw1vLa2U0hZkZqRBUHRz6AIUKC0tCsMhMGggSmcgG2/ZmCAgjKiQKMGJKw7iaIeluizNhjiRtcp07d156hPC3S1xhCb7wi85aU77PPf/73leziW22AIRFxeXwGAwdguFQmlMTAwrKS
'@thumb+ mJDxz19vYOyMzMLM3IyJCKRKJCZ0R6enox6Jzw8/N7A8sThEAgUEdHR3Ph80BUVFQIi8WK4XK5Yk8gKytrYGxsjJybmyN1Ot2mw2AwkGq1mvTw8GBgeYKAfxri4+PzGk4ppKamfjw/P086k87OTouLi0sglrBXoB
'@thumb+ HKHoFTCqhsyLkzaW9vN1MMQPn5TCbTE6cUXm7Atib+GzQDCQkJktjYWB+cUnBkwGKxrLS1tRXV19en19bU5NTVVEk+rSz/4GJvz0dWq/UHPGxdaAZSUlIqYAn24JSCIwPPAL3BWBIoUYt2SZoGmEc01/ce1ozuzm
'@thumb+ 2p65swZpGkdRIPdQjNgL+/fyjlWKwBjk0ROgH/xmazmecXzE3i6tFGtnLkuaj2Jsk7eZlklfR91TtulMDvN/FQGjQDaWlpXyQnJ7+HUwpCoaBAp5vFU6nY/n6+vPDwceX+qstl7PIhU8qpKyS3YgRMXOy6MD6fAy
'@thumb+ Zu4aEUaAYCAgIifX1938Qp4hWIVyG2eWx3ZXySfyxHXVcjqauppkRjfe2hc/Wn+eE+O95iFXQe4ymHH9pNqJCJ/m96xg15YIK2J2gGeDyeDDbh6sUQ8r7yVEJhxzQrv1XLOv7lRNiH56/uPdwy6ijCj2iusY63Tn
'@thumb+ Dk/be5qqEnvIrvyH1QBWQivnSw/2zfjaNPn1huY207NAMcDicPDLyLUyI6r+nSAc1dUtygfRGfvyQapsi0MxPkvpMjJE81bA9+1SiZWDa45M4u3H/PoO/C2nZoBiIiIpKCg4PdcUrsEpwQR+Y2nA4/eKYyVFKreo
'@thumb+ cvk+/kFJfRgiuV+wkVSmZWtYJd3KPhKoceIRNoGdjyoT848gH5vd+WZDab9XesbYdmAG7CpsTExEicUogJ2hnd+3V7i+GnH5v0M9rV0M3cap67oz1/f3byUL6i9u146bef8VQjf/Irr4L44CMkblo0l8AeWMS6q9
'@thumb+ AMQB/Y4+Xl9TpOKcAxlJlMJjyVCjzcOD67UJpSMdzDVQ5bUdlBfClZMaj4dXG51JE4wlEFNtwL4OF3uq7drYiTDV7hV1+HPXCDZCuGHicpLpVh8Qd4KA2agY32gqdAR3e3iNguCN/Blqo8k0vK3dlSmTe/9OAvC8
'@thumb+ uw5uuLI2gGNtoLVlZWnk1NTV2Y1k6e1c1om9GemJ2ebLxv+LljvbKvhWZgo71gs9AMoF6w3iYUi8UFer0eT3UONAPQC1rj4+OjcEoBKlBkNBrxVOcAb0R/gYEgLEEQYWFhUbAMGrgRc9GlhO4FdDThu8rs7Ozvm5
'@thumb+ ubzTDJjJxvNrq7uy0KheIBeuHF8i+AjchA1zG6EaEzRqIlgcspFF5OQ+HdNBCVzBnh6uoahMTd3Ny2Yekttvg/IYh/AJ8/Z9Z+W7HdAAAAAElFTkSuQmCC
