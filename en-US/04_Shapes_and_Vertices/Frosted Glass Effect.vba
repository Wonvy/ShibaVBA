'@id frosted-glass-effect
'@name Frosted Glass Effect
'@desc Apply a frosted glass background picture fill to selected layers. [Click] Apply the frosted glass effect using saved parameters. [Shift+Click] Open the parameter dialog to adjust transparency, blur, and brightness (format: Transparency|Blur|Brightness, e.g., 20|5|10). [Note] Temporarily hides selected and overlying layers, exports the background image, and applies it as a picture fill.
'@author Xiaowan Briefing
'@icon mso:ObjectPictureFill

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

Sub bt_GlassEffect()
    On Error GoTo hexit

    Dim userInput As String
    Dim params() As String
    Dim transparency As Integer
    Dim blur As Integer
    Dim brightness As Integer
    

    If isShiftPressed Then
        ' 显示参数输入对话框
        userInput = InputBox("Enter parameters (format: Transparency|Blur|Brightness), e.g., 20|5|10", "Parameter Settings", "0|20|5")
        
        If userInput <> "" Then
            ' 解析参数
            params = Split(userInput, "|")
            
            If UBound(params) >= 2 Then
                transparency = val(params(0))
                blur = val(params(1))
                brightness = val(params(2))
                
                ' 保存到注册表
                SaveSetting "ProcessLayersAndFillImages", "Settings", "Transparency", transparency
                SaveSetting "ProcessLayersAndFillImages", "Settings", "Blur", blur
                SaveSetting "ProcessLayersAndFillImages", "Settings", "Brightness", brightness
                
                MsgBox "Parameters saved!" & vbCrLf & _
                       "Transparency: " & transparency & vbCrLf & _
                       "Blur: " & blur & vbCrLf & _
                       "Brightness: " & brightness
            Else
                MsgBox "Invalid parameter format! Please use: Transparency|Blur|Brightness"
                Exit Sub
            End If
        Else
            Exit Sub
        End If
    Else
        ' 从注册表获取保存的参数，如果为空则使用默认值
        transparency = val(GetSetting("ProcessLayersAndFillImages", "Settings", "Transparency", "0"))
        blur = val(GetSetting("ProcessLayersAndFillImages", "Settings", "Blur", "20"))
        brightness = val(GetSetting("ProcessLayersAndFillImages", "Settings", "Brightness", "5"))
    End If
    
    ' 调用主函数
    Call ProcessLayersAndFillImages(transparency, blur, brightness)
    Exit Sub
hexit:
    WriteLog "bt_GlassEffect", Err.Number, Err.Description

End Sub

Function ProcessLayersAndFillImages(Optional transparency As Integer = 0, Optional blur As Integer = 20, Optional brightness As Integer = 5) As Boolean
    
    Dim selectedShapes As Collection
    Dim hiddenShapes As Collection
    Dim slideWidth As Single
    Dim slideHeight As Single
    Dim exportPath As String
    Dim shp As shape
    Dim selectedZOrder As Long
    Dim i As Long
    Dim shapeLeft As Single
    Dim shapeTop As Single
    Dim shapeWidth As Single
    Dim shapeHeight As Single
    Dim fillOffsetX As Single
    Dim fillOffsetY As Single
    Dim originallySelectedShapes As Collection
    Dim cleanupShp As shape
    Dim cleanupI As Long
    
    On Error GoTo ErrorHandler
    
    ' 保存用户最初选择的所有图层
    Set originallySelectedShapes = New Collection
    For i = 1 To ActiveWindow.Selection.ShapeRange.count
        originallySelectedShapes.add ActiveWindow.Selection.ShapeRange(i)
    Next i
    
    ' 初始化集合
    Set selectedShapes = New Collection
    Set hiddenShapes = New Collection
    
    ' 获取幻灯片尺寸
    slideWidth = ActivePresentation.PageSetup.slideWidth
    slideHeight = ActivePresentation.PageSetup.slideHeight
    
    ' ===== 步骤1: 隐藏图层并做标记 =====
    ' 获取选中图层中Z顺序最小的值（最底层的图层）
    selectedZOrder = originallySelectedShapes(1).ZOrderPosition
    For i = 2 To originallySelectedShapes.count
        If originallySelectedShapes(i).ZOrderPosition < selectedZOrder Then
            selectedZOrder = originallySelectedShapes(i).ZOrderPosition
        End If
    Next i
    
    ' 遍历所有形状
    For i = 1 To ActiveWindow.View.slide.Shapes.count
        Set shp = ActiveWindow.View.slide.Shapes(i)
        
        ' 检查是否是需要隐藏的图层（Z顺序大于等于选中图层中最小Z顺序）
        If shp.ZOrderPosition >= selectedZOrder Then
            ' 添加到隐藏集合
            hiddenShapes.add shp
            
            ' 隐藏形状
            shp.Visible = msoFalse
            
            ' 添加隐藏标记
            shp.Tags.add "HiddenLayer", "True"
        Else
            ' 如果Z顺序小于选中图层，添加到选中集合
            selectedShapes.add shp
            shp.Tags.add "SelectedLayer", "True"
        End If
    Next i
    
    Debug.Print "Hid " & hiddenShapes.count & " layer(s)"
    Debug.Print "Selected " & selectedShapes.count & " layer(s)"
    
    ' ===== 步骤2: 导出高清背景PNG =====
    exportPath = Environ("TEMP") & "\background_slide_temp.png"
    ActiveWindow.Selection.SlideRange(1).Export exportPath, ".png"
    
    ' ===== 步骤3: 显示隐藏的图层并选择原始图层 =====
    ' 显示所有隐藏的图层
    For i = 1 To hiddenShapes.count
        Set shp = hiddenShapes(i)
        shp.Visible = msoTrue
        shp.Tags.add "RestoredLayer", "True"
    Next i
    
    ' 选择用户最初选择的所有图层
    originallySelectedShapes(1).Select
    For i = 2 To originallySelectedShapes.count
        originallySelectedShapes(i).Select msoFalse
    Next i
    
    Debug.Print "Restored " & hiddenShapes.count & " hidden layer(s)"
    
    ' ===== 步骤4: 为选中的图层设置图片填充 =====
    ' 遍历所有当前选中的图层
    For i = 1 To ActiveWindow.Selection.ShapeRange.count
        Set shp = ActiveWindow.Selection.ShapeRange(i)
        
        ' 获取形状的位置和尺寸
        shapeLeft = shp.left
        shapeTop = shp.top
        shapeWidth = shp.width
        shapeHeight = shp.height
        
        ' 计算填充偏移量（基于形状在幻灯片中的位置）
        ' 图形中心相对于幻灯片中心的偏移
        fillOffsetX = (shapeLeft + shapeWidth / 2) - (slideWidth / 2)
        fillOffsetY = (shapeTop + shapeHeight / 2) - (slideHeight / 2)
        
        ' 设置图片填充
        With shp
            With .Fill
                .UserPicture exportPath
                
                ' 重置所有图片效果
                While .PictureEffects.count > 0
                    .PictureEffects.Delete 1
                Wend
                
                ' 添加新的模糊效果
                .PictureEffects.Insert(msoEffectBlur, 1).EffectParameters(1).Value = blur
                
                ' 添加亮度对比度效果
                ' 换算：百分比转换为brightnessContrast值（-100到100范围，每1对应1%）
                .PictureEffects.Insert(msoEffectBrightnessContrast, 2).EffectParameters(1).Value = brightness / 100
                
                ' 透明度自动换算：整数转换为0-1范围
                .transparency = transparency / 100
            End With

            ' 移除旧的亮度设置方法
            ' .PictureFormat.Brightness = 0.5 + (brightness / 100 * 0.5)

            With .PictureFormat.Crop
                ' 设置偏移：负值表示向相反方向移动
                .PictureOffsetX = -fillOffsetX
                .PictureOffsetY = -fillOffsetY
                .PictureWidth = slideWidth
                .PictureHeight = slideHeight
            End With
            
        End With
        
        ' 添加填充标记
        shp.Tags.add "ImageFilled", "True"
    Next i
    
    Debug.Print "Configured " & ActiveWindow.Selection.ShapeRange.count & " selected layer(s) with picture fill"
    
    ' 清理所有添加的tag标记
    For cleanupI = 1 To ActiveWindow.View.slide.Shapes.count
        Set cleanupShp = ActiveWindow.View.slide.Shapes(cleanupI)
        
        ' 删除所有标记
        On Error Resume Next
        cleanupShp.Tags.Delete "HiddenLayer"
        cleanupShp.Tags.Delete "SelectedLayer"
        cleanupShp.Tags.Delete "RestoredLayer"
        cleanupShp.Tags.Delete "ImageFilled"
        On Error GoTo 0
    Next cleanupI
    
    Debug.Print "Cleared all tag markers"
    
    ProcessLayersAndFillImages = True
    Exit Function
    
ErrorHandler:
    WriteLog "ProcessLayersAndFillImages", Err.Number, Err.Description
    ProcessLayersAndFillImages = False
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAL2SURBVFhH7ZffT1JhHMb9C/
'@thumb+ pHnDnvmJuWmzPTtWptNbvtyru20lJALculpiK2bopsOi+1pkj+wIGBB1FrubCRlog6awiUqSDC4em873mZRvySPKytHvbs7Lzf9+X5fL97b07WX6G8vLwTMpmsMDs7uzAnJ6dASufm5p7Kz88/yaJFkXCNRgOTyQ
'@thumb+ SDwSCZjUYjzGYzFArFJIsWRTq3WCzIlFQq1a8AZDSELlNqb283sGhRxw4Q5hHc2UBwexXhkJ8tHkhSgHAogN2VEXhnGuGZrscPex9Cfi+ripIUILD5Dm5OAQ9XA49Fjk1zNXYcw6wqSlIA36oebnOV0H0dtXuqGl
'@thumb+ sLT1lVlLQTcNuEYKUQfFuYQi0F2HWOsKooae8AH4Rv3QDvmxZ4Z5uwvdQPPrDFqqIkBYgo5Pcg5HNRoGhlBCCR/gOkBeALhGBb8eLj+nfw4TBbTU9HBvDtBaEefI/SOh3ON45igHOwyoH2gzzsa9+w6tpmK/F1JA
'@thumb+ DSeST8bL0OZ4Tnxfuj0M052Q4gGOLRPW7HlWY9rnUaYVr4wiqxlTLALu3cRsPLGl7h3N0RagJxqWkMY2/XEBZ+vYZFlApwJUodihVaVLRMYOrDV/YvvyslAF8giE7W+eHwwxCXH4xDO+PE4+EF+h7ZV6IcFiD0MM
'@thumb+ eBSAogdh4/PGIK0TyO/qllPNLaUC7sjYaINYmEAOTCJeo82gTiauuEcDFFiLKG5JOICWB6PYl9HkcKj5hAVLTq8cLiSGkSMQGsnAlOzz49SG57dEgypzIJi91FATo6OmIDfHbt0YPld1Lv/rATTaKoZgjy3jkKoF
'@thumb+ LFAVje3KPh6QIQx5tEsVyL2p4kAJ9cfhTVDlGTA+m64NYgLtwbRZ9xCQ8H5imU7MZL3HxmjQ8wzZnh2uFR0zNLLe/9M1d1W9HcP495hxfPJxZx/YkFGv1ibADhc+k0x3G0mAm1tbVZWbQo8q2mVCqNarXaSOiO0+
'@thumb+ TGqwSr2XtXV5epsrJSxaL/eWVl/QR9WqM+6E/ijgAAAABJRU5ErkJggg==
