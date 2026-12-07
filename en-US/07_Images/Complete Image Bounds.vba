'@id complete-image-bounds
'@name Complete Image Bounds
'@desc Complete or restore the full bounds of cropped images on the slide.
'@author Xiaowan Briefing
'@icon mso:ObjectPictureFill

Option Explicit
Option Base 0

Sub bt_PictureFillScreen()
    On Error GoTo hexit
    Dim aShp As shape
    Dim bShp As shape
    Dim cshp As ShapeRange
    Dim oShpA As ShapeRange
    Dim oShpB As ShapeRange
    Dim oShpC As ShapeRange
    Dim oShpD As ShapeRange
    Dim tempShp As shape
    
    Dim oSld As slide
    Dim sWidth As Double
    Dim sHeight As Double
    Dim pWidth As Double
    Dim pHeight As Double
    Dim oScaleWidth As Double
    Dim oScaleHeight As Double
    Dim Original_Height As Double
    Dim Original_Width As Double
    Dim oleft As Double
    Dim oTop As Double
    
    Dim pleft As Double
    Dim pright As Double
    Dim ptop As Double
    Dim pbottom As Double
    
    Dim owidth As Double
    Dim oheight As Double
    
    Dim oTip As String
    
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then
        MsgBox "Please select a picture"
        Exit Sub
    End If
    
    With ActivePresentation.PageSetup
        sWidth = .slideWidth
        sHeight = .slideHeight
    End With
    
    Set oSld = ActiveWindow.Selection.SlideRange(1)
    
    oTip = "Adjust the image safe area, then click Image Fill again"
    
    ' 添加裁剪保护区域
    If ActiveWindow.Selection.ShapeRange.count = 1 Then
        Set aShp = ActiveWindow.Selection.ShapeRange(1)
        If aShp.name = "CropRectangle" Then
            
            Set bShp = ActiveWindow.Selection.ShapeRange(1)
            ' 寻找原图片
            ' 删除所有图片tag
            For Each tempShp In oSld.Shapes
                With tempShp
                    If .Tags("Crop") = "CropOriginal" Then
                        Set aShp = tempShp
                        
                        Exit For
                    End If
                End With
            Next
            
        Else
            ' 删除所有图片tag
            For Each tempShp In oSld.Shapes
                With tempShp
                    If .Tags("Crop") = "" Then
                    Else
                        .Tags.Delete ("Crop")
                    End If
                End With
            Next
            
            
            Call aShp.Tags.add("Crop", "CropOriginal")
            Set bShp = oSld.Shapes.AddShape(msoShapeRectangle, aShp.left, aShp.top, aShp.width, aShp.height)
            With bShp
                .line.Weight = 5
                .line.foreColor.RGB = RGB(0, 255, 255)
                .line.style = msoLineSingle
                .line.Visible = msoFalse
                .name = "CropRectangle"
                .Fill.foreColor.RGB = RGB(0, 255, 0)
                .Fill.transparency = 0.9
                .TextFrame.VerticalAnchor = msoAnchorTop
                With .TextFrame.TextRange
                    .Text = oTip
                    .Font.size = 18
                    .Font.Color = RGB(0, 255, 0)
                End With
                .Select msoTrue
            End With
            Exit Sub
        End If
        
    End If
    
    
    '    If aShp.Type <> 11 And aShp.Type <> 13 Then Exit Sub
    
    ' 还原图片原始大小并删除
    
    
    With aShp.Duplicate
        .Visible = msoFalse
        .ScaleWidth 1, msoTrue
        .ScaleHeight 1, msoTrue
        pWidth = .PictureFormat.Crop.PictureWidth
        pHeight = .PictureFormat.Crop.PictureHeight
        .Delete
    End With
    
    Set oShpA = aShp.Duplicate
    Set oShpB = aShp.Duplicate
    oShpA.top = aShp.top
    oShpA.left = aShp.left
    oShpB.top = aShp.top
    oShpB.left = aShp.left
    
    
    ' 缩放比例
    oScaleWidth = aShp.PictureFormat.Crop.PictureWidth / pWidth
    oScaleHeight = aShp.PictureFormat.Crop.PictureHeight / pHeight
    
    ' 图片裁剪
    With aShp.PictureFormat
        pleft = .CropLeft
        pright = .CropRight
        ptop = .CropTop
        pbottom = .CropBottom
    End With
    
    ' 创建测试图形1
    oleft = aShp.left
    oTop = aShp.top
    owidth = Abs(pleft) * oScaleWidth
    oheight = aShp.PictureFormat.Crop.PictureHeight
    
    With oShpA.PictureFormat
        .CropLeft = .CropLeft + (bShp.left - aShp.left + bShp.width) / oScaleWidth
    End With
    oShpA.LockAspectRatio = msoFalse
    oShpA.width = sWidth - oShpA.left
    
    With oShpB.PictureFormat
        .CropRight = .CropRight + (aShp.width - (bShp.left - aShp.left)) / oScaleWidth
    End With
    oShpB.LockAspectRatio = msoFalse
    oShpB.width = oShpB.left + oShpB.width
    oShpB.left = 0
    
    ' 组合图形
    ActiveWindow.Selection.Unselect
    oShpA.Select msoFalse
    oShpB.Select msoFalse
    aShp.Select msoFalse
    
    ActiveWindow.Selection.ShapeRange.Copy
    
    DoEvents
    Set oShpC = oSld.Shapes.PasteSpecial(ppPastePNG)
    oShpC.left = oShpB.left
    oShpC.top = oShpB.top
    oShpA.Delete
    oShpB.Delete
    ActiveWindow.Selection.Unselect
    aShp.Visible = msoFalse
    
    oShpC.Copy
    DoEvents
    Set cshp = aShp.Duplicate
    
    With cshp
        .Visible = msoFalse
        .ScaleWidth 1, msoTrue
        .ScaleHeight 1, msoTrue
        pWidth = .PictureFormat.Crop.PictureWidth
        pHeight = .PictureFormat.Crop.PictureHeight
        .Delete
    End With
    
    ' 缩放比例
    oScaleWidth = oShpC.PictureFormat.Crop.PictureWidth / pWidth
    oScaleHeight = oShpC.PictureFormat.Crop.PictureHeight / pHeight
    
    DoEvents
    Set oShpA = oSld.Shapes.Paste
    Set oShpB = oSld.Shapes.Paste
    oShpA.top = oShpC.top
    oShpA.left = oShpC.left
    oShpB.top = oShpC.top
    oShpB.left = oShpC.left
    
    With oShpA.PictureFormat
        .CropTop = .CropTop + (bShp.top - oShpC.top + bShp.height) / oScaleHeight
    End With
    oShpA.LockAspectRatio = msoFalse
    oShpA.height = sHeight - oShpA.top
    
    With oShpB.PictureFormat
        .CropBottom = .CropBottom + (oShpC.height - (bShp.top - oShpC.top)) / oScaleHeight
    End With
    oShpB.LockAspectRatio = msoFalse
    oShpB.height = oShpB.top + oShpB.height
    oShpB.top = 0
    
    ' 组合图形
    ActiveWindow.Selection.Unselect
    oShpA.Select msoFalse
    oShpB.Select msoFalse
    oShpC.Select msoFalse
    
    ActiveWindow.Selection.ShapeRange.Copy
    DoEvents
    
    Set oShpD = oSld.Shapes.PasteSpecial(ppPastePNG)
    oShpD.left = 0
    oShpD.top = 0
    oShpA.Delete
    oShpB.Delete
    oShpC.Delete
    bShp.Delete
    
    ActiveWindow.Selection.Unselect
    Exit Sub
hexit:     WriteLog "bt_ToPicture", Err.Number, Err.Description
End Sub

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
