'@id random-rotation
'@name Random Rotation
'@desc Select multiple shapes. [Click] Randomly rotate selected shapes between 0 and 360 degrees. [Shift+Click] Prompt for a maximum rotation angle.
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

Sub bt_RandomRotation()
    ' 随机旋转功能
    ' 默认点击：所选图形随机旋转0-360度
    ' Shift+点击：弹出输入框指定最大旋转角度
    On Error GoTo hexit
    
    Dim selectedShapes As ShapeRange
    Dim maxAngle As Double
    Dim userInput As String
    Dim i As Long
    Dim randomAngle As Double
    Dim isShiftPressed As Boolean
    
    ' 检查是否有选中的形状
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then
        MsgBox "Please select shapes!", vbExclamation, "Notice"
        Exit Sub
    End If
    
    Set selectedShapes = ActiveWindow.Selection.ShapeRange
    
    ' 检查是否至少选择了一个形状
    If selectedShapes.count < 1 Then
        MsgBox "Please select at least one shape!", vbExclamation, "Notice"
        Exit Sub
    End If
    
    ' 检测是否按住Shift键
    isShiftPressed = (GetKeyState(vbKeyShift) And &H8000) <> 0
    
    ' 确定最大旋转角度
    If isShiftPressed Then
        ' Shift+点击：弹出输入框指定最大角度
        userInput = InputBox("Please enter the maximum rotation angle (degrees):" & vbCrLf & _
                            "Currently selected " & selectedShapes.count & " shape(s)" & vbCrLf & _
                            "Shapes will be randomly rotated between 0 and the specified angle", _
                            "Specify Maximum Rotation Angle", 360)
        
        ' 检查用户是否取消
        If userInput = "" Then
            MsgBox "Operation canceled", vbInformation, "Notice"
            Exit Sub
        End If
        
        ' 验证输入的角度
        If IsNumeric(userInput) Then
            maxAngle = CDbl(userInput)
            If maxAngle < 0 Or maxAngle > 360 Then
                MsgBox "Angle must be between 0 and 360 degrees!", vbExclamation, "Input Error"
                Exit Sub
            End If
        Else
            MsgBox "Please enter a valid number!", vbExclamation, "Input Error"
            Exit Sub
        End If
    Else
        ' 普通点击：默认360度
        maxAngle = 360
    End If
    
    ' 初始化随机数种子
    Randomize
    
    ' 开始随机旋转图形
    For i = 1 To selectedShapes.count
        ' 生成0到maxAngle之间的随机角度
        randomAngle = Rnd() * maxAngle
        
        ' 设置图形旋转角度
        selectedShapes(i).Rotation = randomAngle
    Next i
    Exit Sub
    ' 显示完成消息
    MsgBox "Random rotation complete!" & vbCrLf & _
           "Successfully rotated " & selectedShapes.count & " shape(s)" & vbCrLf & _
           "Rotation range: 0-" & maxAngle & " degrees", vbInformation, "Done"
    
hexit:     WriteLog "bt_RandomRotation", Err.Number, Err.Description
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
