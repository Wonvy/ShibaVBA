'@id random-transparency
'@name Random Transparency
'@desc Select multiple shapes. [Click] Randomize transparency of selected shapes between 0% and 100%. [Shift+Click] Prompt for a maximum transparency percentage.
'@author Xiaowan Briefing
'@icon mso:ObjectEffectGlowGallery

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

Sub bt_RandomOpacity()
    ' 随机透明度功能
    ' 默认点击：所选图形随机透明度0-100%
    ' Shift+点击：弹出输入框指定最大透明度
    On Error GoTo hexit
    
    Dim selectedShapes As ShapeRange
    Dim maxOpacity As Double
    Dim userInput As String
    Dim i As Long
    Dim randomOpacity As Double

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
    

    ' 确定最大透明度
    If isShiftPressed Then
        ' Shift+点击：弹出输入框指定最大透明度
        userInput = InputBox("Please enter the maximum transparency (%):" & vbCrLf & _
                            "Currently selected " & selectedShapes.count & " shape(s)" & vbCrLf & _
                            "Shapes will be randomly adjusted between 0 and the specified transparency" & vbCrLf & _
                            "100% = fully opaque, 0% = fully transparent", _
                            "Specify Maximum Transparency", 100)
        
        ' 检查用户是否取消
        If userInput = "" Then
            MsgBox "Operation canceled", vbInformation, "Notice"
            Exit Sub
        End If
        
        ' 验证输入的透明度
        If IsNumeric(userInput) Then
            maxOpacity = CDbl(userInput)
            If maxOpacity < 0 Or maxOpacity > 100 Then
                MsgBox "Transparency must be between 0% and 100%!", vbExclamation, "Input Error"
                Exit Sub
            End If
        Else
            MsgBox "Please enter a valid number!", vbExclamation, "Input Error"
            Exit Sub
        End If
    Else
        ' 普通点击：默认100%
        maxOpacity = 100
    End If
    
    ' 初始化随机数种子
    Randomize
    
    ' 开始随机调整透明度
    For i = 1 To selectedShapes.count
        ' 生成0到maxOpacity之间的随机透明度
        randomOpacity = Rnd() * maxOpacity
        
        ' 设置图形透明度（透明度值需要转换为0-1之间的小数）
        selectedShapes(i).Fill.transparency = 1 - (randomOpacity / 100)
        
        ' 如果图形有线条，也调整线条透明度
        If selectedShapes(i).line.Visible = msoTrue Then
            selectedShapes(i).line.transparency = 1 - (randomOpacity / 100)
        End If
    Next i
    Exit Sub
    ' 显示完成消息
    MsgBox "Random transparency adjustment complete!" & vbCrLf & _
           "Successfully adjusted " & selectedShapes.count & " shape(s)" & vbCrLf & _
           "Transparency range: 0-" & maxOpacity & "%", vbInformation, "Done"
    
hexit:     WriteLog "bt_RandomOpacity", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAETSURBVFhHYxhsgFFLS0vG3N
'@thumb+ xcmRZYTU1NEmoPJkhJSVFoaWlZumzZsturVq16uHLlygfUxCAzFy9efKOmpmZKTEyMENRaOGBuampa+ujRo/+0BpcvX/5fVVXVAbUXAnR0dKSXLFlyF6qG5mDq1KnHgNZyQWwHAmD8qICCCCpPczBz5szTPDw8Al
'@thumb+ DrwQ5QBsUTVJ7mAOiAU6MOGHXAqANGHTDqgFEHjDpg1AGjDhh8Dli9evXANUo1NDQkFi5ceBsqT3MwefLkw0BrOSC2QwAjqMcC6jTQGhw+fPh/ORBA7UUAUHepsrKyc/r06UdAQQSKJyrj01OmTDlYVlZWERwcjO
'@thumb+ J7dMAFih9aYKDZeC0eAMDAAAAZ9srp/ax20gAAAABJRU5ErkJggg==
