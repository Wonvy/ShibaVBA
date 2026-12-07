'@id random-size
'@name Random Size
'@desc Select multiple shapes. [Click] Randomly resize proportionally between the minimum and maximum dimensions of the selected shapes. [Shift+Click] Randomly adjust width between the minimum and maximum widths while keeping height unchanged. [Ctrl+Click] Randomly adjust height between the minimum and maximum heights while keeping width unchanged.
'@author Xiaowan Briefing
'@icon mso:ControlPropertyWidthValue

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

Sub bt_RandomSize()
    ' 随机大小功能
    ' 选择任意数量的图形，根据所选图形的最大和最小尺寸之间随机调整
    ' 默认保持比例，Ctrl+点击随机高度，Shift+点击随机宽度
    ' 最大和最小的两个形状不调整
    On Error GoTo hexit
    Dim shp As shape
    Dim selectedShapes As ShapeRange
    Dim minWidth As Single, maxWidth As Single
    Dim minHeight As Single, maxHeight As Single
    Dim randomWidth As Single, randomHeight As Single
    Dim randomScale As Single
    Dim mode As String
    Dim minWidthShape As shape, maxWidthShape As shape
    Dim minHeightShape As shape, maxHeightShape As shape
    Dim i As Long
    Dim centerX As Single, centerY As Single
    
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
    
    ' 检测按键模式
    If isCtrlPressed Then
        mode = "height" ' Ctrl+点击：随机高度
    ElseIf isShiftPressed Then
        mode = "width"  ' Shift+点击：随机宽度
    Else
        mode = "scale"  ' 默认：保持比例
    End If
    
    ' 初始化最大最小值
    minWidth = selectedShapes(1).width
    maxWidth = selectedShapes(1).width
    minHeight = selectedShapes(1).height
    maxHeight = selectedShapes(1).height
    Set minWidthShape = selectedShapes(1)
    Set maxWidthShape = selectedShapes(1)
    Set minHeightShape = selectedShapes(1)
    Set maxHeightShape = selectedShapes(1)
    
    ' 遍历所有选中的形状，找出最大和最小尺寸及其对应的形状
    For Each shp In selectedShapes
        ' 检查宽度
        If shp.width < minWidth Then
            minWidth = shp.width
            Set minWidthShape = shp
        End If
        If shp.width > maxWidth Then
            maxWidth = shp.width
            Set maxWidthShape = shp
        End If
        
        ' 检查高度
        If shp.height < minHeight Then
            minHeight = shp.height
            Set minHeightShape = shp
        End If
        If shp.height > maxHeight Then
            maxHeight = shp.height
            Set maxHeightShape = shp
        End If
    Next shp
    
    ' 检查是否有尺寸差异
    If minWidth = maxWidth And minHeight = maxHeight Then
        MsgBox "All selected shapes have the same dimensions, so random resizing cannot be applied!", vbInformation, "Notice"
        Exit Sub
    End If
    
    ' 调整所有选中的图形（除了最大和最小的）
    For i = 1 To selectedShapes.count
        Set shp = selectedShapes(i)
        
        ' 检查是否需要跳过最大和最小的形状
        Dim shouldSkip As Boolean
        shouldSkip = False
        
        If mode = "scale" Or mode = "width" Then
            ' 跳过最大和最小宽度的形状
            If shp Is minWidthShape Or shp Is maxWidthShape Then
                shouldSkip = True
            End If
        End If
        
        If mode = "height" Then
            ' 跳过最大和最小高度的形状
            If shp Is minHeightShape Or shp Is maxHeightShape Then
                shouldSkip = True
            End If
        End If
        
        ' 如果不跳过，则进行调整
        If Not shouldSkip Then
            ' 记录调整前的中心位置
            centerX = shp.left + shp.width / 2
            centerY = shp.top + shp.height / 2
            
            Select Case mode
                Case "scale"
                    ' 默认模式：保持比例
                    If minWidth <> maxWidth And minHeight <> maxHeight Then
                        ' 生成随机缩放比例（在最小和最大比例之间）
                        Dim minScale As Single, maxScale As Single
                        minScale = minWidth / shp.width
                        maxScale = maxWidth / shp.width
                        randomScale = minScale + (maxScale - minScale) * Rnd()
                        shp.width = shp.width * randomScale
                        shp.height = shp.height * randomScale
                    ElseIf minWidth <> maxWidth Then
                        ' 只有宽度不同，按宽度比例缩放
                        minScale = minWidth / shp.width
                        maxScale = maxWidth / shp.width
                        randomScale = minScale + (maxScale - minScale) * Rnd()
                        shp.width = shp.width * randomScale
                        shp.height = shp.height * randomScale
                    ElseIf minHeight <> maxHeight Then
                        ' 只有高度不同，按高度比例缩放
                        minScale = minHeight / shp.height
                        maxScale = maxHeight / shp.height
                        randomScale = minScale + (maxScale - minScale) * Rnd()
                        shp.width = shp.width * randomScale
                        shp.height = shp.height * randomScale
                    End If
                    
                Case "width"
                    ' Shift+点击：随机宽度
                    If minWidth <> maxWidth Then
                        randomWidth = minWidth + (maxWidth - minWidth) * Rnd()
                        shp.width = randomWidth
                    End If
                    ' 高度保持不变
                    
                Case "height"
                    ' Ctrl+点击：随机高度
                    If minHeight <> maxHeight Then
                        randomHeight = minHeight + (maxHeight - minHeight) * Rnd()
                        shp.height = randomHeight
                    End If
                    ' 宽度保持不变
            End Select
            
            ' 重新设置中心位置，保持图形中心不变
            shp.left = centerX - shp.width / 2
            shp.top = centerY - shp.height / 2
        End If
    Next i
hexit:     WriteLog "bt_RandomSize", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAARuSURBVFhHYxgUwNDQkEVHR0
'@thumb+ dRRkZGSUREhKYYCJS1tLRkoVZDAMjyDRs2fLh06dL3Cxcu0BRfvnz5x8qVK68CrWWD2A4E0tLSylevXv3zn07g9OnT94HWIhwACnqQ66DyNAfHjx+/DbR21AGjDkA4AJQLbty4AZWmPTh58uRzoLUIB2hoaEjMmD
'@thumb+ Fj/RYg2LRp02ZaYqAVWydPnjwbaC0LxHYgCAsL0zY2NraHcmkOgCWhY2BgoCiUy8AQFBSkGBERYQbl0hx4eHiYe3t7C0C5DAyurq6ivr6+ylAuzYGdnZ0K0E4uKJeBAeh747i4uGAol+bAz88vBBgFElAuA4Ozsz
'@thumb+ Ofra0tQoDGAFj7Sri7uyNyQVRUlFFMTEwQlEtzAIz/YJQQAHECAgI0oFyaAxcXFw17e3tuKBecC+RCQ0ONoFyaA2AIGIGiHcqFlAPAKHCHcmkOfHx8PFDKAWC24HdycpKCcpEBo5SUFIecey4iwQDFcGAmKA0G5s
'@thumb+ EFHEAKpA8kjgIsLCykgImeHcoFZ0MzYDaMgHIZXEpX+nrWbjzv3bD1lkvpssM6IaVqIHFgaSmzePHic4cPH76yf//+y8j4yJEjV+bOnbsNqAxcxJrENFu6V64+79Ow7YZH9frjTmVLTUHiIAAMgUgvLy+Eh4HxIQ
'@thumb+ QUBDcU3SpWe/s27/ocPuXCf9+mnd+dixZ6gxUBAajSun79OrRKwQTASuYpUBk8tFxKlqQEdBz4Hz7p/H+fph1PnIsXm4DEHR0d5czNzUEhBAGRQUHq0e5Gho7VWx39mnd/Du459h/o+7vGETUGUCVgIMjAIAWstn
'@thumb+ 9A7cMAx44fvwNVCgeWSX1eQA+9DO45DnaETeVGXW9zDSOgh4WhSoAOiPQW8M6fnO/bsvtdINDF/m17/3vVrL/iWrp0pmvpsiWuZUBctW6JYUBu1Y0rl15D7cMAZ08dv6gb2lDgXr1+GVhP2fLFriVLZnnVbn7g37
'@thumb+ rnf2DXYaAjdj10Tm2NzEUuiBScy/k867c+Duk98d+3cft/n8Zt/4OAiiOmXobjqNl3/1sntu25fe3iY6h9GODimWMnzVKnHYid9xBFb0D7AbCZILPDJp7971G76QjUaiioqWF0r14TAwyBHwHt+/+DXOtZu+GmW+
'@thumb+ nyZa6lyzeDceW6zUaBBU3Xr156BbUPA5w7deKCbnhDFTAEtoL1lCzb5FyydAUwBJ6AQ6Dz4H/f5p1v3MpWukBtRgUuFasjfFv3/ICkgS239H0LtKBSYACsP2XOk5gGTGKbnX2atr8AmQlMC69dSpfaQaWwA9fKVe
'@thumb+ GgkAifDE657+zz58MbKoRywalTp54AlbFCVDMwOBUuCvdr3fMnbNI5UI4ibDkMuFSsjPCu23QDGG+PgZqOGIZXK4HEQX26VatWXQX2bO6AGpbI+OzZs3cWLVq0F6gM7ADjyBZTt4pVl70btj30qt10wbl8OcktLl
'@thumb+ CBwqbokcMLLdVgAJR6cWG473Wii7nULH15gEyQOEZpOEgAAwMAJ34MpzFe7LsAAAAASUVORK5CYII=
