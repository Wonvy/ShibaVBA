'@id distribute-horizontal-enhanced
'@name Enhanced Horizontal Distribute
'@desc Adjust horizontal spacing. [Click] Default horizontal distribution. [Ctrl+Click] Zero spacing. [Shift+Click] Distribute horizontally using the first gap as the spacing.
'@author Xiaowan Briefing
'@icon mso:AlignDistributeHorizontally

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

Public Sub AlignDistributeHorizontally2()
    On Error GoTo hexit
    If isShiftPressed Then
        设置为第一水平间距
    ElseIf isCtrlPressed Then
        设置为第一水平间距 True
    Else
        Application.CommandBars.ExecuteMso "AlignDistributeHorizontally"
    End If
hexit:
End Sub

Sub 设置为第一水平间距(Optional ospacing As Boolean)
    On Error GoTo hexit
    Dim oShp As shape, oShptemp As shape
    Dim oShpFirst As shape, oShpSecond As shape
    Dim selectedShapes As ShapeRange
    Dim textBoxes As Object
    Dim textBoxArray() As Variant
    Dim i As Integer, j As Integer
    Dim spacing As Long
    Dim tempLeft As Long
    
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
        spacing = oShpSecond.left - oShpFirst.left - oShpFirst.width
    End If
    
    tempLeft = oShpFirst.left + oShpFirst.width

    ' 遍历排序后的数组，并替换文字
    For i = LBound(textBoxArray) + 1 To UBound(textBoxArray)
        If Not IsEmpty(textBoxArray(i)) Then
            Set oShptemp = textBoxArray(i)(2)
            oShptemp.left = tempLeft + spacing
            tempLeft = tempLeft + spacing + oShptemp.width
            If oShptemp.HasTextFrame Then oShptemp.TextFrame.TextRange.Text = i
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAALfSURBVFhHYxgFo2DIADk5Of
'@thumb+ HExMRZBQUFy3Nzc5eg4/z8fBC92t/fPwyqhbqAi4tLY+rUqX8+f/78/8OHD//fv3+Pgj99+vT/xo0b/+Pi4vqgWogHdnZ2BpaWlv5GRkbeyNjQ0NAHKOdrbGwsDFSmsGDBgnf/8YAnT578j4mJaYOYSgJIS0tbsW
'@thumb+ 3btv979uz5v3PnTjjet2/f/3nz5v13cnLyByoTmzt3Ll4HPHjwgDwHAONu2ffv36HGoIKTJ0/+B4UOUBmpDmADYi4g5kDDnFCaEYghAJSIQPGIDRw+fPi/lZWVH1AZUQ6Ij49vApmZmpq6tLOz82JbW9tZZNzV1X
'@thumb+ UemJCP6ujoqIHUgQE1HQBMhI0gM4GWXYMKY4DFixf/FxERMQSpAwMaOeAsVBgDLFu27AsfH58+SB0YEHKAqampO1AZL9ABb6HCWAHIAbGxsTUgM9vb209DhTHA0qVLiXfAkSNH/nt6ehYBs6UbMBt+hApjBffv3/
'@thumb+ +fkJAw28bGxgjogOv//v2DyqACkhxw9OhRUMreFxgYuHLRokU/oMJYwd27d/9nZWVd8PHxmd/d3f3m9+/fUBlUQJIDQFFgZmYGSgPiRGZDgmmAZAdYWFj4AJWJEJkIG0BmUtUB5OSCjo4OnA5YsWIF7R1QW1t76/
'@thumb+ Hjx/8fPXoEFgfhhw8f/n/69On/mTNn/gfWrkYgdWAAcsDHj9gTOCgXkOiAZpCZISEh2cDquxNUNCNjYEnZHhUV1aChoSEBUgcGeXl5q0DVKTZw/Pjx/8AaMRCoTJTIREh6ZQTU1N3T03O3r6/vRm9vLxxPmDDhRl
'@thumb+ 1d3S1gbegAVCZBMwcAAaiGEgRifixYAIiZgFgFWBB9gNqFFTx//vx/dHR0O1At9YGQkJA6sHT7duLECXC6ACVOZHzs2LH/27dvBxXFXVAt1AVqamo8bm5uQQ4ODlHAojYCG3ZxcYlxdHTUg2oZBaNgFBABGBgAip
'@thumb+ KsyypVcGUAAAAASUVORK5CYII=
