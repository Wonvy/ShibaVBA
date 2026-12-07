'@id distribute-vertical-enhanced
'@name Enhanced Vertical Distribute
'@desc Adjust vertical spacing. [Click] Default vertical distribution. [Ctrl+Click] Zero spacing. [Shift+Click] Distribute vertically using the first gap as the spacing.
'@author Xiaowan Briefing
'@icon mso:AlignDistributeVertically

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

Public Sub AlignDistributeVertically2()
    On Error GoTo hexit
    If isShiftPressed Then
        设置为第一垂直间距
    ElseIf isCtrlPressed Then
        设置为第一垂直间距 True
    Else
        Application.CommandBars.ExecuteMso "AlignDistributeVertically"
    End If
hexit:
End Sub

Sub 设置为第一垂直间距(Optional ospacing As Boolean)
    On Error GoTo hexit
    Dim oShp As shape, oShptemp As shape
    Dim oShpFirst As shape, oShpSecond As shape
    Dim selectedShapes As ShapeRange
    Dim textBoxes As Object
    Dim textBoxArray() As Variant
    Dim i As Integer, j As Integer
    Dim spacing As Long
    Dim tempTop As Long
    
    Set selectedShapes = ActiveWindow.Selection.ShapeRange
    If selectedShapes.count < 2 Then Exit Sub
    
    ReDim textBoxArray(selectedShapes.count - 1)
    
    ' 填充
    For i = 1 To selectedShapes.count
        Set oShp = selectedShapes(i)
        textBoxArray(i - 1) = Array(oShp.top, oShp.left, oShp)
    Next i

    ' 排序
    For i = LBound(textBoxArray) To UBound(textBoxArray)
        For j = i + 1 To UBound(textBoxArray)
            If textBoxArray(i)(0) > textBoxArray(j)(0) Or _
                (textBoxArray(i)(0) = textBoxArray(j)(0) And textBoxArray(i)(1) > textBoxArray(j)(1)) Then
                ' 交换数组元素
                Dim temp As Variant
                temp = textBoxArray(i)
                textBoxArray(i) = textBoxArray(j)
                textBoxArray(j) = temp
            End If
        Next j
    Next i

    '返回最上方图层的间距’
    Set oShpFirst = textBoxArray(LBound(textBoxArray))(2)
    Set oShpSecond = textBoxArray(LBound(textBoxArray) + 1)(2)
    
    If ospacing = True Then
        spacing = 0
    Else
        spacing = oShpSecond.top - oShpFirst.top - oShpFirst.height
    End If
    
    tempTop = oShpFirst.top + oShpFirst.height
    
    ' 遍历排序后的数组，并替换文字
    For i = LBound(textBoxArray) + 1 To UBound(textBoxArray)
        If Not IsEmpty(textBoxArray(i)) Then
            Set oShptemp = textBoxArray(i)(2)
            oShptemp.top = tempTop + spacing
            tempTop = tempTop + spacing + oShptemp.height
        End If
    Next i
    Exit Sub
hexit:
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAK7SURBVFhHYxgqgDUyMrK1oK
'@thumb+ BgZX5+/pLc3FwMDBVf7e/vHwbVQ1XA2djYePPjx4//P3z48P/9+/cY+NOnT/9v3LjxPy4urg+qh6qAo6Oj4+x/AuDJkyf/Y2Ji2qB6qAo42traCDrgwYMHow6gnQOAaeA81B6c4Pnz5/+jo6PboXqoCjjKy8uvHD
'@thumb+ 9+/P+RI0f+Hz58GEwfPXoUzAbhY8eO/d++ffv/2NjYLqge6gJHR0dbOzu7QCsrKz9LS0tvT0/PImBw7wOy/YFivra2tn5OTk7BQDUqUC3kA1lZWQlWVlYNIFMVikGGSgKxGBQLKSsruwUGBq4EssWBWBRJThaIYf
'@thumb+ pUhYSE1NXU1HiAbOJBYmLirNmzZ39csGDBu7lz52Lg+fPnvwHKfVy0aNEPEH/evHlv0dWAMFD+XVdX1wc3N7cgqNHEAWCxuuL79+/QpEUZOHny5H9g9ERBjSYOgMp2UJFLDQBKrDY2NhFQo4kDIAeAyndqAFAOGX
'@thumb+ XA0HTA169foUZQBkClJ8kOyM7OXgdqXDx+/BhcwWDD9+/f/3/37l2scjD89OlTcPHs7OwcBzWaOABqVgELoy5gud4CbOE0ouP4+PjapKSk2ZmZmRehYg3I8kj8NiDuABbjelCjqQr0fXx85kPZtAHAisWmrKzsfG
'@thumb+ dn51lQewAJn2pvb7/e3d39prW1FcQ/gywPVH8hPT19HdAIbohJZAJQzbdv3z5ockIFf//+/f/r1y8oDxMAHfcIaIQAxCQygampqfeePXugRpIG+vr6bgCN4IeYRCYAOWDXrl1QI0kDvb29ow6g3AEmJia+Bw4cgB
'@thumb+ pJGgCmgbtAIyhzALCN5wFs0Xxbvnz516VLl34hBi9btuzLihUrvhUVFV0AGsEHMYlMAIwCXmDbz4CPjw+E9YnFIiIihlpaWqA2JRPEpEELGBgA+eKq8NG7p3QAAAAASUVORK5CYII=
