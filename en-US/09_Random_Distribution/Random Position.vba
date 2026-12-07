'@id random-position
'@name Random Position
'@desc Select multiple shapes. [Click] Randomly duplicate all selected shapes across the entire slide. [Shift+Click] Randomly duplicate the other shapes inside the bounds of the last selected shape (excluding the last selected shape). [Ctrl+Click] Randomly duplicate the other shapes outside the bounds of the last selected shape (excluding the last selected shape).
'@author Xiaowan Briefing
'@icon mso:ObjectSizeAndPositionDialog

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

Sub bt_RandomPosition()
    ' 随机位置功能
    ' 默认点击弹出输入框，输入总数量
    ' 所选图形会在幻灯片中随机复制，总数达到输入数量
    ' 位置在幻灯片中随机放置，空间不够时允许重叠
    ' Shift+点击：在最后选择的图形范围内随机创建
    On Error GoTo hexit
    
    Dim shp As shape
    Dim selectedShapes As ShapeRange
    Dim totalCount As Long
    Dim userInput As String
    Dim slideWidth As Single, slideHeight As Single
    Dim i As Long, j As Long
    Dim newShape As shape
    Dim randomX As Single, randomY As Single
    Dim shapeWidth As Single, shapeHeight As Single
    Dim overlap As Boolean
    Dim maxAttempts As Long
    Dim attemptCount As Long
    Dim existingShapes() As shape
    Dim existingCount As Long
    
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
    Dim isShiftPressed As Boolean
    isShiftPressed = (GetKeyState(vbKeyShift) And &H8000) <> 0
    
    ' 检测是否按住Ctrl键
    Dim isCtrlPressed As Boolean
    isCtrlPressed = (GetKeyState(vbKeyControl) And &H8000) <> 0

    ' 确定放置范围
    Dim placementArea As String
    Dim lastSelectedShape As shape
    Dim areaLeft As Single, areaTop As Single, areaWidth As Single, areaHeight As Single
    Dim shapesToCopy As ShapeRange
    Dim copyCount As Long
    
    If isShiftPressed Then
        ' Shift+点击：在最后选择的图形范围内，不复制最后选择的图形
        If selectedShapes.count < 2 Then
            MsgBox "Shift+Click requires at least 2 selected shapes!", vbExclamation, "Notice"
            Exit Sub
        End If
        
        Set lastSelectedShape = selectedShapes(selectedShapes.count)
        areaLeft = lastSelectedShape.left
        areaTop = lastSelectedShape.top
        areaWidth = lastSelectedShape.width
        areaHeight = lastSelectedShape.height
        placementArea = "Inside the last selected shape bounds"
        
        ' 创建不包含最后选择图形的ShapeRange
        Set shapesToCopy = ActiveWindow.Selection.ShapeRange
        copyCount = selectedShapes.count - 1
    ElseIf isCtrlPressed Then
        ' Ctrl+点击：在最后选择的图形区域外，不复制最后选择的图形
        If selectedShapes.count < 2 Then
            MsgBox "Ctrl+Click requires at least 2 selected shapes!", vbExclamation, "Notice"
            Exit Sub
        End If
        
        Set lastSelectedShape = selectedShapes(selectedShapes.count)
        areaLeft = 0
        areaTop = 0
        areaWidth = ActivePresentation.PageSetup.slideWidth
        areaHeight = ActivePresentation.PageSetup.slideHeight
        placementArea = "Outside the last selected shape bounds"
        
        ' 创建不包含最后选择图形的ShapeRange
        Set shapesToCopy = ActiveWindow.Selection.ShapeRange
        copyCount = selectedShapes.count - 1
    Else
        ' 普通点击：在整个幻灯片范围内，复制所有选中的图形
        areaLeft = 0
        areaTop = 0
        areaWidth = ActivePresentation.PageSetup.slideWidth
        areaHeight = ActivePresentation.PageSetup.slideHeight
        placementArea = "Across the entire slide"
        
        Set shapesToCopy = selectedShapes
        copyCount = selectedShapes.count
    End If
    
    ' 弹出输入框确认总数量
    If isShiftPressed Then
        userInput = InputBox("Please enter the total count (excluding the last selected shape):" & vbCrLf & _
                            "Currently selected " & selectedShapes.count & " shape(s)" & vbCrLf & _
                            "Will duplicate " & copyCount & " shape(s) (excluding the last selected shape)" & vbCrLf & _
                            "Placement area: " & placementArea, _
                            "Confirm Total Count", copyCount * 3)
    ElseIf isCtrlPressed Then
        userInput = InputBox("Please enter the total count (excluding the last selected shape):" & vbCrLf & _
                            "Currently selected " & selectedShapes.count & " shape(s)" & vbCrLf & _
                            "Will duplicate " & copyCount & " shape(s) (excluding the last selected shape)" & vbCrLf & _
                            "Placement area: " & placementArea, _
                            "Confirm Total Count", copyCount * 3)
    Else
        userInput = InputBox("Please enter the total count (including selected shapes):" & vbCrLf & _
                            "Currently selected " & selectedShapes.count & " shape(s)" & vbCrLf & _
                            "Will duplicate " & copyCount & " shape(s)" & vbCrLf & _
                            "Placement area: " & placementArea, _
                            "Confirm Total Count", copyCount * 3)
    End If
    
    ' 检查用户是否取消
    If userInput = "" Then
        'MsgBox "操作已取消", vbInformation, "提示"
        Exit Sub
    End If
    
    ' 验证输入的数量
    If IsNumeric(userInput) Then
        totalCount = CLng(userInput)
        If totalCount < copyCount Then
            MsgBox "Total count cannot be less than the number of shapes to duplicate!", vbExclamation, "Input Error"
            Exit Sub
        End If
    Else
        MsgBox "Please enter a valid number!", vbExclamation, "Input Error"
        Exit Sub
    End If
    
    ' 计算平均图形尺寸和可用空间
    Dim avgWidth As Single, avgHeight As Single
    Dim totalArea As Single, availableArea As Single
    Dim maxPossibleCount As Long
    
    avgWidth = 0
    avgHeight = 0
    For i = 1 To copyCount
        avgWidth = avgWidth + shapesToCopy(i).width
        avgHeight = avgHeight + shapesToCopy(i).height
    Next i
    avgWidth = avgWidth / copyCount
    avgHeight = avgHeight / copyCount
    
    ' 计算理论上最多能放置多少个图形（考虑间距）
    Dim margin As Single
    margin = 1 ' 图形间距
    Dim effectiveWidth As Single, effectiveHeight As Single
    effectiveWidth = avgWidth + margin
    effectiveHeight = avgHeight + margin
    
    maxPossibleCount = Int((areaWidth / effectiveWidth)) * Int((areaHeight / effectiveHeight))
    
    ' 如果请求的数量超过理论最大值，给出提示但不阻止
    If totalCount > maxPossibleCount Then
        MsgBox "Notice: Requested count " & totalCount & " exceeds the ideal capacity of " & maxPossibleCount & " shape(s)." & vbCrLf & _
               "Overlapping shape placement will be allowed.", vbInformation, "Space Notice"
    End If
    
    ' 初始化现有图形数组
    ReDim existingShapes(1 To totalCount)
    existingCount = 0
    
    ' 将原始选中的图形添加到现有图形数组
    For i = 1 To copyCount
        existingCount = existingCount + 1
        Set existingShapes(existingCount) = shapesToCopy(i)
    Next i
    
    ' 如果是Shift模式，还需要添加最后选择的图形（作为边界参考）
    If isShiftPressed Then
        existingCount = existingCount + 1
        Set existingShapes(existingCount) = lastSelectedShape
    End If
    
    ' 计算需要复制的数量
    Dim needCopyCount As Long
    needCopyCount = totalCount - copyCount
    
    ' 开始复制图形
    For i = 1 To needCopyCount
        ' 随机选择一个原始图形进行复制
        Dim sourceIndex As Long
        sourceIndex = Int(Rnd() * copyCount) + 1
        
        ' 复制图形
        Set newShape = shapesToCopy(sourceIndex).Duplicate(1)
        
        ' 获取新图形的尺寸
        shapeWidth = newShape.width
        shapeHeight = newShape.height
        
        ' 尝试找到不重叠的位置
        maxAttempts = 200 ' 减少最大尝试次数，避免无限循环
        attemptCount = 0
        overlap = True
        
        Do While overlap And attemptCount < maxAttempts
            ' 生成随机位置（在指定范围内，考虑图形尺寸，避免超出边界）
            randomX = areaLeft + shapeWidth / 2 + (areaWidth - shapeWidth) * Rnd()
            randomY = areaTop + shapeHeight / 2 + (areaHeight - shapeHeight) * Rnd()
            
            ' 如果是Ctrl模式，检查是否在排除区域内
            If isCtrlPressed Then
                If IsInExcludedArea(randomX, randomY, shapeWidth, shapeHeight, lastSelectedShape) Then
                    overlap = True
                    attemptCount = attemptCount + 1
                    GoTo NextAttempt
                End If
            End If
            
            ' 检查是否与现有图形重叠
            overlap = False
            For j = 1 To existingCount
                If ShapesOverlap(newShape, existingShapes(j), randomX, randomY) Then
                    overlap = True
                    Exit For
                End If
            Next j
            
NextAttempt:
            attemptCount = attemptCount + 1
        Loop
        
        ' 如果找到合适位置，设置新位置
        If Not overlap Then
            newShape.left = randomX - shapeWidth / 2
            newShape.top = randomY - shapeHeight / 2
        Else
            ' 如果找不到不重叠的位置，允许重叠放置
            Do
                randomX = areaLeft + shapeWidth / 2 + (areaWidth - shapeWidth) * Rnd()
                randomY = areaTop + shapeHeight / 2 + (areaHeight - shapeHeight) * Rnd()
                
                ' 如果是Ctrl模式，确保不在排除区域内
                If isCtrlPressed Then
                    If Not IsInExcludedArea(randomX, randomY, shapeWidth, shapeHeight, lastSelectedShape) Then
                        Exit Do
                    End If
                Else
                    Exit Do
                End If
            Loop
            
            newShape.left = randomX - shapeWidth / 2
            newShape.top = randomY - shapeHeight / 2
        End If
        
        ' 将新图形添加到现有图形数组
        existingCount = existingCount + 1
        Set existingShapes(existingCount) = newShape
    Next i
    
    ' 显示完成消息
    Dim actualCount As Long
    actualCount = existingCount
    Exit Sub
    MsgBox "Random position duplication complete!" & vbCrLf & _
           "Successfully placed " & actualCount & " shape(s) (target: " & totalCount & "）" & vbCrLf & _
           "Duplicated " & copyCount & " original shape(s)" & vbCrLf & _
           "Placement area: " & placementArea & vbCrLf & _
           "Ideal capacity is approx. " & maxPossibleCount & " shape(s)" & vbCrLf & _
           "Some shapes may overlap", vbInformation, "Done"
    
hexit:     WriteLog "bt_RandomPosition", Err.Number, Err.Description
End Sub

Function IsInExcludedArea(x As Single, y As Single, shapeWidth As Single, shapeHeight As Single, excludedShape As shape) As Boolean
    Dim margin As Single
    margin = 1 ' 图形之间的最小间距
    
    ' 计算排除区域的边界
    Dim excludedLeft As Single, excludedTop As Single, excludedRight As Single, excludedBottom As Single
    excludedLeft = excludedShape.left - margin
    excludedTop = excludedShape.top - margin
    excludedRight = excludedShape.left + excludedShape.width + margin
    excludedBottom = excludedShape.top + excludedShape.height + margin
    
    ' 检查点是否在排除区域内
    IsInExcludedArea = Not (x < excludedLeft Or x > excludedRight Or _
                           y < excludedTop Or y > excludedBottom)
End Function

Function ShapesOverlap(shape1 As shape, shape2 As shape, newX As Single, newY As Single) As Boolean
    Dim margin As Single
    margin = 1 ' 图形之间的最小间距
    
    ' 计算新图形的边界
    Dim newLeft As Single, newTop As Single, newRight As Single, newBottom As Single
    newLeft = newX - shape1.width / 2 - margin
    newTop = newY - shape1.height / 2 - margin
    newRight = newX + shape1.width / 2 + margin
    newBottom = newY + shape1.height / 2 + margin
    
    ' 计算现有图形的边界
    Dim existingLeft As Single, existingTop As Single, existingRight As Single, existingBottom As Single
    existingLeft = shape2.left - margin
    existingTop = shape2.top - margin
    existingRight = shape2.left + shape2.width + margin
    existingBottom = shape2.top + shape2.height + margin
    
    ' 检查是否重叠
    ShapesOverlap = Not (newRight < existingLeft Or newLeft > existingRight Or _
                        newBottom < existingTop Or newTop > existingBottom)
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAQiSURBVFhHYxi0QMEwhA9E+/
'@thumb+ r6Knt5ecn5+/vLe3h4KIH4UFoBmzhITEdHR1pJSUlZRERECR2DxLW0tGTBluACntXrK31b9lx3zZzo6u9qou/n52fs4+NjAsQWQIusQDTQIjNs4nZ2diaLFy8+ffny5R8XLlz4jo5B4itXrrwKtIYNYhsacKtcXx
'@thumb+ TQtu9/SO/x/z7Nux451mzXgkoRDQ4fPnz9Px5w+vTp+0BlmA7wBFnevv+/f+ve/76N2/8Hdh0GOmLnE+fixSZQJcQAxv3791+G2oUVHD9+/DZQHbIDahjdqzcU+gN9HtR95L9fy+7/PkAHgPjBoJBo3PHEtWK1GV
'@thumb+ QxIUC6AwyCquW8ajf9Du0//d+9et0Vr7rNTwI7Dv73qFp33qtuy7uIKZf+u5at2ARVTgiQ7gDDkAplULB7N2y9rOlbqOxeufpk+OQL/+2yZlTaZM1wD+o68t+tfMV+qHJCgHQHWCS067iVrzxnGNelBOK7V629Ej
'@thumb+ 75/H+ngvmtIL5T4YJs58JFG0BsIgDpDjCJaRNS88+Xh3IZ3avWgB3gmDe/HSrGoOmdpwJlEgLkJEJU4Fq17lbkrFv/bfMWwx1AAiAjDRgasgBLL0UZGRlQaaVsGlYx2Ta1d5O+Z0oWrPTS1NQUhyonBEh3AMjyDR
'@thumb+ s2fLh06RK4tLpx9dKLW1cuPLl25eJbEP/q1as/ZsyYsQ6qnBAg3QHS0tLKQEv+QOWxgm1AAFVOCJDuAFDQg3wKlccKNm3atBmqnBAYdcAQdAAoEV6/jrcG/b9169ZdUOWEAOkOALVQVq1adRVYT98BSZ47ffzcuZ
'@thumb+ NHzpw5dfwyiH/27Nm7U6ZMmQVVTgiQ7gAoYAVikCC7XlRLv03+ovWyznlxMDEgZgFiYgDZDoADj+p192Lm3P3vWLCoBypECiDdAYbRLRLmUU1GUC7Wysgout4cyiQESHeAZVK3tkfl2ofWGdPAlsAdULCgGcR3Ll
'@thumb+ na7ly8ZDeITQQgIwTADZI9oGbYc5Pwekv3KlCD5Px/2+zp9Y758xJDJ5wBtoiW74UqJwRId4BeSJUUsEn2KXTC6f9edZueetdveQ1qDwLF7vk0bPsJah25lq5YCVVOCJCXCIFREO7bsvtHUPdRYKN0F7hV7N+2F9
'@thumb+ goPfHfp2H7RZfSpbRvkLhUrI7wbd3zA9Q0923a/j8Y6BhgtFyyzZmlAFVCDCDfASDgWrkKHBJhwHj3bdx53qp0lyRUimhw6NCh21C7sIJTp049ASrD7gAQcC1fFe/dsGO3bUK9oYelsYG9vb2xs7OzCRBbuLq6Wj
'@thumb+ k6Olo6ODiYoYuDaEtLS5O5c+duAZae4FIVHYPEFy1aBErQoIKPMHBzcxME9vf4Qdjb21sAxAfRwE4pWAxdHOgIUKcWVGqCfIgLE2c57QEDAwAk6wUkoDvjxQAAAABJRU5ErkJggg==
