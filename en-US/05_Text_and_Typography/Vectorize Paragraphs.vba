'@id vectorize-paragraphs
'@name Vectorize Paragraphs
'@desc Convert paragraphs in selected text boxes into editable vector shapes.
'@author Xiaowan Briefing
'@icon mso:XDInsertPictureControl

Option Explicit
Option Base 0

Public Sub bt_TextOutline()
    On Error GoTo hexit
    Dim oSld As slide, oShp As shape
    If ActiveWindow.Selection.Type = ppSelectionNone Then Exit Sub
    Set oSld = ActiveWindow.Selection.SlideRange(1)
    For Each oShp In ActiveWindow.Selection.ShapeRange
        TextOutLineBool oSld, oShp
    Next
    Exit Sub
hexit:     WriteLog "bt_TextOutline", Err.Number, Err.Description
End Sub

Function TextOutLineBool(oSld As slide, oShp As shape)
    On Error GoTo hexit
    'On Error Resume Next
    Dim rg As ShapeRange
    Dim oShp2 As shape, oShp3 As shape, oShpCopy As shape
    Dim oNameA As String, oNameB As String, strTimeName As String
    Dim hasAni As Boolean
    
    '包含文字 填充无 轮廓无
    If oShp.HasTextFrame And oShp.Fill.Visible = msoFalse And oShp.line.Visible = msoFalse Then
        TextAddTags oShp
        
        strTimeName = Replace(Now(), "/", "")
        strTimeName = Replace(strTimeName, ":", "")
        strTimeName = Replace(strTimeName, " ", "")
        oNameA = oShp.ID & "_01"
        oNameB = oShp.ID & "_02"
        
        '添加图形1
        Set oShpCopy = oShp.Duplicate(1)
        With oShpCopy
            .left = oShp.left
            .top = oShp.top
        End With
        
        oShp.name = oNameA
        Set oShp2 = oSld.Shapes.AddShape(msoShapePie, -100, -100, 20, 20)
        oShp2.name = oNameB
        
        '布尔运算
        Set rg = oSld.Shapes.Range(Array(oNameA, oNameB))
        rg.MergeShapes (msoMergeSubtract)
        rg.Select (1)
        
        '新图形
        Set oShp3 = ActiveWindow.Selection.ShapeRange(1)
        copy_ShapeStype oShpCopy, oShp3 '记录属性
        
        '拷贝动画
        If hasAnimation(oSld, oShpCopy) Then
            oShpCopy.PickupAnimation
            oShp3.ApplyAnimation '粘贴动画
        End If
        
        
        '记录偏移坐标
        oShp3.Tags.add "offsetTop", oShp3.top - oShpCopy.top
        oShp3.Tags.add "offsetLeft", oShp3.left - oShpCopy.left
        oShp3.Tags.add "offsetWidth", oShp3.width
        oShp3.Tags.add "offsetHeight", oShp3.height
        
        'Debug.Print "oShp3: " & oShp3.width
        'Debug.Print "oShp3.offsetWidth: " & oShp3.Tags("offsetWidth")
        
        exchange_TowShapesStyle oShp3, oShpCopy, False
        
        oShpCopy.Delete '删除原始图层
        ActiveWindow.Selection.Unselect '取消选择
        
        
    End If
    Exit Function
hexit:     WriteLog "TextOutLineBool", Err.Number, Err.Description
End Function

Function TextAddTags(oShp As shape)
    On Error Resume Next
    With oShp
        
        'lb_logNumShape.Caption = Val(lb_logNumShape.Caption) - 1 '添加标记
        
        .Tags.add "top", .top
        .Tags.add "left", .left
        .Tags.add "width", .width
        .Tags.add "height", .height
        
        '形状阴影
        If .Shadow.Visible Then
            .Tags.add "ShadowVisible", "1"
            .Tags.add "ShadowBlur", .Shadow.blur
            .Tags.add "ShadowOffsetX", .Shadow.OffsetX
            .Tags.add "ShadowOffsetY", .Shadow.OffsetY
            .Tags.add "ShadowSize", .Shadow.size
        Else
            .Tags.add "ShadowVisible", "0"
        End If
        
        '形状轮廓
        If .line.Visible Then
            .Tags.add "lineVisible", "1"
            .Tags.add "LineWeight", .line.Weight
        Else
            .Tags.add "lineVisible", "0"
        End If
        
        
        .Tags.add "ShapeReflection", .Reflection.offset '形状映像
        .Tags.add "ShapeGlow", .Glow.Radius '形状发光
        .Tags.add "SoftEdge", .SoftEdge.Radius  '柔化边缘
        
        '形状三维格式
        If .ThreeD.Visible Then
            .Tags.add "ShapeThreeDVisible", "1"
            .Tags.add "ShapeBevelTopDepth", .ThreeD.BevelTopDepth  '顶部棱台-高度
            .Tags.add "ShapeBevelTopInset", .ThreeD.BevelTopInset '顶部棱台-宽度
            .Tags.add "ShapeBevelBottomDepth", .ThreeD.BevelBottomDepth  '底部棱台-高度
            .Tags.add "ShapeBevelBottomInset", .ThreeD.BevelBottomInset '底部棱台-宽度
            If .ThreeD.Depth = 36 Then
                .Tags.add "ShapeDepth", 0 '深度-大小 bug
            Else
                .Tags.add "ShapeDepth", .ThreeD.Depth '深度-大小
            End If
            
            .Tags.add "ShapeContourWidth", .ThreeD.ContourWidth '曲面图-大小
            .Tags.add "ShapeZ", .ThreeD.Z '距底边高度
        Else
            .Tags.add "ShapeThreeDVisible", "1"
        End If
        
        '文字格式
        If .HasTextFrame Then
            If .TextFrame.HasText Then
                .Tags.add "HasText", "1" 'Text
                .Tags.add "Text", .TextFrame.TextRange.Text  'Text
                .Tags.add "FontSize", .TextFrame.TextRange.Font.size  '字号
                .Tags.add "FontColor", .TextFrame.TextRange.Font.Color  '字号
                .Tags.add "FontBold", .TextFrame.TextRange.Font.Bold  '字号
                .Tags.add "FontItalic", .TextFrame.TextRange.Font.Italic  '倾斜
                
                .Tags.add "FontName", .TextFrame.TextRange.Font.name  '字号
                .Tags.add "NameAscii", .TextFrame.TextRange.Font.NameAscii  '字号
                .Tags.add "NameComplexScript", .TextFrame.TextRange.Font.NameComplexScript  '字号
                .Tags.add "NameFarEast", .TextFrame.TextRange.Font.NameFarEast  '字号
                .Tags.add "NameOther", .TextFrame.TextRange.Font.NameOther  '字号
                .Tags.add "FontNameAscii", .TextFrame.TextRange.Font.NameAscii  '字号
                .Tags.add "TextAlignment", .TextFrame.TextRange.ParagraphFormat.Alignment '字号
                
                .Tags.add "FontSpacing", .TextFrame2.TextRange.Font.spacing   '字间距
                .Tags.add "SpaceWithin", .TextFrame.TextRange.ParagraphFormat.SpaceWithin   '行间距
                .Tags.add "SpaceBefore", .TextFrame.TextRange.ParagraphFormat.SpaceBefore   '段前距
                .Tags.add "SpaceAfter", .TextFrame.TextRange.ParagraphFormat.SpaceAfter   '段后距
                
                
                .Tags.add "MarginBottom", .TextFrame.MarginBottom '下边距
                .Tags.add "MarginLeft", .TextFrame.MarginLeft '左边距
                .Tags.add "MarginRight", .TextFrame.MarginRight '右边距
                .Tags.add "MarginTop", .TextFrame.MarginTop '上边距
                .Tags.add "LineRuleAfter", .TextFrame.TextRange.ParagraphFormat.LineRuleAfter
                
                .Tags.add "Alignment", .TextFrame.TextRange.ParagraphFormat.Alignment '对齐方式
                .Tags.add "WordWrap", .TextFrame.WordWrap '自动换行
                .Tags.add "AutoSize", .TextFrame.AutoSize '自动大小
                
                '文字阴影
                If .TextFrame2.TextRange.Font.Shadow.Visible Then
                    .Tags.add "TextShadowBlur", .TextFrame2.TextRange.Font.Shadow.blur
                    .Tags.add "TextShadowOffsetX", .TextFrame2.TextRange.Font.Shadow.OffsetX
                    .Tags.add "TextShadowOffsetY", .TextFrame2.TextRange.Font.Shadow.OffsetY
                    .Tags.add "TextShadowSize", .TextFrame2.TextRange.Font.Shadow.size
                End If
                
                '文字轮廓
                If .TextFrame2.TextRange.Font.line.Visible Then
                    .Tags.add "TextLineWeight", .TextFrame2.TextRange.Font.line.Weight
                End If
                
                '文字映像
                If .TextFrame2.TextRange.Font.Reflection.offset >= 0 Then
                    .Tags.add "TextReflection", .TextFrame2.TextRange.Font.Reflection.offset
                Else
                    .Tags.add "TextReflection", 0
                End If
                
                
                '文字发光
                .Tags.add "TextGlow", .TextFrame2.TextRange.Font.Glow.Radius
                
                '文字三维格式
                If .TextFrame2.ThreeD.Visible Then
                    .Tags.add "TextBevelTopDepth", .TextFrame2.ThreeD.BevelTopDepth  '顶部棱台-高度
                    .Tags.add "TextBevelTopInset", .TextFrame2.ThreeD.BevelTopInset '顶部棱台-宽度
                    .Tags.add "TextBevelBottomDepth", .TextFrame2.ThreeD.BevelBottomDepth  '底部棱台-高度
                    .Tags.add "TextBevelBottomInset", .TextFrame2.ThreeD.BevelBottomInset '底部棱台-宽度
                    If .TextFrame2.ThreeD.Depth = 36 Then
                        .Tags.add "TextDepth", 0 '深度-大小 bug
                    Else
                        .Tags.add "TextDepth", .TextFrame2.ThreeD.Depth '深度-大小
                    End If
                    .Tags.add "TextContourWidth", .TextFrame2.ThreeD.ContourWidth '曲面图-大小
                    .Tags.add "TextZ '", .TextFrame2.ThreeD.Z '距底边高度
                End If
            End If
        End If
    End With
End Function

Function copy_ShapeStype(ShpA As shape, ShpB As shape)
    On Error GoTo hexit
    Dim m As String
    m = "T_"
    
    ShpB.name = ShpA.name
    
    With ShpB
        .Tags.add m & "hasText", "1" '字体框架
        .Tags.add m & "Left", ShpA.left '左
        .Tags.add m & "Top", ShpA.top '上
        .Tags.add m & "Width", ShpA.width '宽度
        .Tags.add m & "Heigth", ShpA.height '高度
        
        .Tags.add m & "Text", ShpA.TextFrame.TextRange.Text '文本
        .Tags.add m & "FontColor", ShpA.TextFrame.TextRange.Font.Color '颜色
        
        .Tags.add m & "FontName", ShpA.TextFrame.TextRange.Font.name '字体
        .Tags.add m & "FontNameAscii", ShpA.TextFrame.TextRange.Font.NameAscii '字体
        .Tags.add m & "NameComplexScript", ShpA.TextFrame.TextRange.Font.NameComplexScript '字体
        .Tags.add m & "NameFarEast", ShpA.TextFrame.TextRange.Font.NameFarEast '字体
        .Tags.add m & "NameOther", ShpA.TextFrame.TextRange.Font.NameOther '字体
        
        .Tags.add m & "FontBold", ShpA.TextFrame.TextRange.Font.Bold '加粗
        .Tags.add m & "FontSize", ShpA.TextFrame.TextRange.Font.size '字号
        .Tags.add m & "FontUnderline", ShpA.TextFrame.TextRange.Font.Underline '下划线
        .Tags.add m & "FontItalic", ShpA.TextFrame.TextRange.Font.Italic '斜体
        .Tags.add m & "FontSpacing", ShpA.TextFrame2.TextRange.Font.spacing '字间距
        
        .Tags.add m & "MarginTop", ShpA.TextFrame2.MarginTop '上边距
        .Tags.add m & "MarginRight", ShpA.TextFrame2.MarginRight '右边距
        .Tags.add m & "MarginBottom", ShpA.TextFrame2.MarginBottom '下边距
        .Tags.add m & "MarginLeft", ShpA.TextFrame2.MarginLeft '左边距
        
        '轮廓
        .Tags.add m & "TextLineDashStyle", ShpA.TextFrame2.TextRange.Font.line.DashStyle '轮廓样式
        .Tags.add m & "TextLineWeight", ShpA.TextFrame2.TextRange.Font.line.Weight '轮廓粗细
        .Tags.add m & "TextLineForeColor", ShpA.TextFrame2.TextRange.Font.line.foreColor '颜色1
        .Tags.add m & "TextLineFillBackColor", ShpA.TextFrame2.TextRange.Font.Fill.backColor '颜色1
        .Tags.add m & "TextLineFillTransparency", ShpA.TextFrame2.TextRange.Font.Fill.transparency '轮廓透明度
        
        '段落
        .Tags.add m & "TextAlignment", ShpA.TextFrame.TextRange.ParagraphFormat.Alignment '对齐方式
        .Tags.add m & "SpaceBefore", ShpA.TextFrame.TextRange.ParagraphFormat.SpaceBefore '段前距
        .Tags.add m & "SpaceWithin", ShpA.TextFrame.TextRange.ParagraphFormat.SpaceWithin '行间距
        .Tags.add m & "SpaceAfter", ShpA.TextFrame.TextRange.ParagraphFormat.SpaceAfter '段后距
        
        .Tags.add m & "LineRuleBefore", ShpA.TextFrame.TextRange.ParagraphFormat.LineRuleBefore '首行缩进1
        .Tags.add m & "LineRuleBefore", ShpA.TextFrame.TextRange.ParagraphFormat.LineRuleAfter '首行缩进2
        .Tags.add m & "LineRuleBefore", ShpA.TextFrame.TextRange.ParagraphFormat.LineRuleWithin '首行缩进3
        
        
        '文字阴影
        If .TextFrame2.TextRange.Font.Shadow.Visible Then
            .Tags.add m & "TextShadowBlur", .TextFrame2.TextRange.Font.Shadow.blur
            .Tags.add m & "TextShadowOffsetX", .TextFrame2.TextRange.Font.Shadow.OffsetX
            .Tags.add m & "TextShadowOffsetY", .TextFrame2.TextRange.Font.Shadow.OffsetY
            .Tags.add m & "TextShadowSize", .TextFrame2.TextRange.Font.Shadow.size
        End If
        
        '文字轮廓
        If .TextFrame2.TextRange.Font.line.Visible Then
            .Tags.add m & "TextLineWeight", .TextFrame2.TextRange.Font.line.Weight
        End If
        
        '文字映像
        If .TextFrame2.TextRange.Font.Reflection.offset >= 0 Then
            .Tags.add m & "TextReflection", .TextFrame2.TextRange.Font.Reflection.offset
        Else
            .Tags.add m & "TextReflection", 0
        End If
        
        
        '文字发光
        .Tags.add m & "TextGlow", .TextFrame2.TextRange.Font.Glow.Radius
        
        '文字三维格式
        If .TextFrame2.ThreeD.Visible Then
            .Tags.add m & "TextBevelTopDepth", .TextFrame2.ThreeD.BevelTopDepth '顶部棱台-高度
            .Tags.add m & "TextBevelTopInset", .TextFrame2.ThreeD.BevelTopInset '顶部棱台-宽度
            .Tags.add m & "TextBevelBottomDepth", .TextFrame2.ThreeD.BevelBottomDepth '底部棱台-高度
            .Tags.add m & "TextBevelBottomInset", .TextFrame2.ThreeD.BevelBottomInset '底部棱台-宽度
            If .TextFrame2.ThreeD.Depth = 36 Then
                .Tags.add m & "TextDepth", 0 '深度-大小 bug
            Else
                .Tags.add m & "TextDepth", .TextFrame2.ThreeD.Depth '深度-大小
            End If
            .Tags.add m & "TextContourWidth", .TextFrame2.ThreeD.ContourWidth '曲面图-大小
            .Tags.add m & "TextZ '", .TextFrame2.ThreeD.Z '距底边高度
        End If
        
    End With
    Exit Function
hexit:     WriteLog "copy_ShapeStype", Err.Number, Err.Description
End Function

Function hasAnimation(oSld As slide, oShp As shape) As Boolean
    Dim oCount As Integer
    Dim i As Integer
    
    oCount = oSld.TimeLine.MainSequence.count
    If oCount <= 0 Then hasAnimation = False
    
    For i = 1 To oCount Step 1
        With oSld.TimeLine.MainSequence(i)
            If .shape.ID = oShp.ID Then
                hasAnimation = True
                Exit Function
            End If
        End With
    Next i
    hasAnimation = False
End Function

Private Function exchange_TowShapesStyle(oShp As shape, oShpText As shape, Optional rules As Boolean = False)
    On Error GoTo hexit
    If rules Then ' 文字属性 替换 形状属性
        With oShp
            If oShpText.ThreeD.Visible Then
                .TextFrame2.ThreeD.BevelTopDepth = oShpText.ThreeD.BevelTopDepth
                .TextFrame2.ThreeD.BevelTopInset = oShpText.ThreeD.BevelTopInset
                .TextFrame2.ThreeD.BevelBottomDepth = oShpText.ThreeD.BevelBottomDepth
                .TextFrame2.ThreeD.BevelBottomInset = oShpText.ThreeD.BevelBottomInset
                .TextFrame2.ThreeD.BevelTopDepth = oShpText.ThreeD.BevelTopDepth
                .TextFrame2.ThreeD.Depth = oShpText.ThreeD.Depth
                .TextFrame2.ThreeD.ContourWidth = oShpText.ThreeD.ContourWidth
                .TextFrame2.ThreeD.RotationX = oShpText.ThreeD.RotationX
                .TextFrame2.ThreeD.RotationY = oShpText.ThreeD.RotationY
                .TextFrame2.ThreeD.RotationZ = oShpText.ThreeD.RotationZ
                
                '.TextFrame2.ThreeD.Z = oShpText.ThreeD.Z
            End If
        End With
        
    Else   '形状属性 替换 文字属性
        With oShp
            If oShpText.TextFrame2.TextRange.Font.Shadow.Visible Then
                
                If oShpText.TextFrame2.TextRange.Font.Shadow.foreColor.Type = 2 Then
                    .Shadow.foreColor.ObjectThemeColor = oShpText.TextFrame2.TextRange.Font.Shadow.foreColor.ObjectThemeColor
                    '.Shadow.ForeColor.Brightness = oShpText.TextFrame2.TextRange.Font.Shadow.ForeColor.Brightness
                    '.Shadow.ForeColor.Brightness = 0.5
                Else
                    .Shadow.foreColor.RGB = oShpText.TextFrame2.TextRange.Font.Shadow.foreColor.RGB
                End If
                '.Shadow.Type = oShpText.TextFrame2.TextRange.Font.Shadow.Type
                .Shadow.style = oShpText.TextFrame2.TextRange.Font.Shadow.style
                .Shadow.blur = oShpText.TextFrame2.TextRange.Font.Shadow.blur
                .Shadow.OffsetX = oShpText.TextFrame2.TextRange.Font.Shadow.OffsetX
                .Shadow.OffsetY = oShpText.TextFrame2.TextRange.Font.Shadow.OffsetY
                .Shadow.size = oShpText.TextFrame2.TextRange.Font.Shadow.size
                .Shadow.transparency = oShpText.TextFrame2.TextRange.Font.Shadow.transparency
                
            Else
                .Shadow.Visible = msoFalse
            End If
            
            
            '文字映像
            If oShpText.TextFrame2.TextRange.Font.Reflection.offset > 0 Then
                .Reflection.offset = oShpText.TextFrame2.TextRange.Font.Reflection.offset
                '.Reflection.Type = oShpText.TextFrame2.TextRange.Font.Reflection.Type
                .Reflection.blur = oShpText.TextFrame2.TextRange.Font.Reflection.blur
                
                .Reflection.size = oShpText.TextFrame2.TextRange.Font.Reflection.size
                .Reflection.transparency = oShpText.TextFrame2.TextRange.Font.Reflection.transparency
            End If
            
            
            If oShpText.TextFrame2.TextRange.Font.Glow.Radius > 0 Then
                .Glow.Radius = oShpText.TextFrame2.TextRange.Font.Glow.Radius
                .Glow.transparency = oShpText.TextFrame2.TextRange.Font.Glow.transparency
            Else
            End If
            
            If oShpText.TextFrame2.TextRange.Font.Glow.Color.Type = 2 Then
                .Glow.Color.ObjectThemeColor = oShpText.TextFrame2.TextRange.Font.Glow.Color.ObjectThemeColor
                .Glow.Color.brightness = oShpText.TextFrame2.TextRange.Font.Glow.Color.brightness
            Else
                .Glow.Color.RGB = oShpText.TextFrame2.TextRange.Font.Glow.Color.RGB
            End If
            
            
            If oShpText.TextFrame2.ThreeD.Visible Then
                
                .ThreeD.BevelTopDepth = oShpText.TextFrame2.ThreeD.BevelTopDepth
                .ThreeD.BevelTopInset = oShpText.TextFrame2.ThreeD.BevelTopInset
                .ThreeD.BevelTopType = oShpText.TextFrame2.ThreeD.BevelTopType
                
                .ThreeD.BevelBottomDepth = oShpText.TextFrame2.ThreeD.BevelBottomDepth
                .ThreeD.BevelBottomInset = oShpText.TextFrame2.ThreeD.BevelBottomInset
                .ThreeD.BevelBottomType = oShpText.TextFrame2.ThreeD.BevelBottomType
                
                If oShpText.TextFrame2.ThreeD.Depth = 36 Then
                    .ThreeD.Depth = 0
                Else
                    .ThreeD.Depth = oShpText.TextFrame2.ThreeD.Depth
                End If
                
                '深度-颜色 2主题色 1一般色 -2默认
                If oShpText.TextFrame2.ThreeD.ExtrusionColor.Type = 2 Then
                    .ThreeD.ExtrusionColor.ObjectThemeColor = oShpText.TextFrame2.ThreeD.ExtrusionColor.ObjectThemeColor
                    
                    '.ThreeD.ExtrusionColor.Brightness = oShpText.TextFrame2.ThreeD.ExtrusionColor.Brightness
                Else
                    Debug.Print TypeName(.ThreeD.ExtrusionColor.RGB)
                    Debug.Print "ExtrusionColor: " & .ThreeD.ExtrusionColor.RGB
                    .ThreeD.ExtrusionColor.RGB = oShpText.TextFrame2.ThreeD.ExtrusionColor.RGB
                End If
                
                '曲面图-颜色
                If oShpText.TextFrame2.ThreeD.ContourColor.Type = msoColorTypeScheme Then
                    .ThreeD.ContourColor.ObjectThemeColor = oShpText.TextFrame2.ThreeD.ContourColor.ObjectThemeColor
                    '.ThreeD.ContourColor.Brightness = oShpText.TextFrame2.ThreeD.ContourColor.Brightness
                Else
                    .ThreeD.ContourColor.RGB = oShpText.TextFrame2.ThreeD.ContourColor.RGB
                End If
                
                
                .ThreeD.ContourWidth = oShpText.TextFrame2.ThreeD.ContourWidth
                .ThreeD.RotationX = oShpText.TextFrame2.ThreeD.RotationX
                .ThreeD.RotationY = oShpText.TextFrame2.ThreeD.RotationY
                .ThreeD.RotationZ = oShpText.TextFrame2.ThreeD.RotationZ
                '.ThreeD.Z = oShpText.TextFrame2.ThreeD.Z
            End If
        End With
    End If
    Exit Function
hexit:     WriteLog "exchange_TowShapesStyle", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAQjSURBVFhH1Zf/T1tVGMZv4q
'@thumb+ aL0Yh/gf4HmBgBmyZiZKtTajKbTQEJEhTRgSyQEMfazg0CGrvQtGPT8aO/SebqHGVhDAbtbXEiY+vYnIE5M2wDK2xlrgPb8vi+x9PCqHzbuD/4JE8azjk9z+e859xyj5KXl5ddXFxsLi0tNRuNxh2KhsrOzn6uoK
'@thumb+ Bgb0lJidlkMn1ATU8oFG6x2WxoaWlBeXl5j2hUlC0aeLNOp9vV2Ngosqqrq8epLUMhGovdbkdDQwPq6+vvNDU1DZJ/2Wg3Nzeft1qtoxaLRQDU1NT8KQC47BUVFV0c3tfXBy0VDAbhdDp59cNUeScBPEkWeowoB+
'@thumb+ U4TaWqKjIzM3fK3JQ2c5nkGE3l9XrBZ0HmprRlowDiszOIR8NIxO7Llgfl8Xig1+vflbkpPTrA/Dxmw9cwPXQMt9QvEbl6nECmZeeCNANIzM1QeBsmes2YOGchW3F3rEv2LkgzgHh0CpO+rwjAgsn+g5joqcedke
'@thumb+ 9k74K0q0BsFpFfXbTy/SKctyEaTH+wtDsDpPj927h7/SytvB3R0BDm4zHZsyBNAdai/y9AdC6G8fBfCEf++/leqx4KYCb6N466r8DU3IVPv1ExNHZL9ixoamYWP/82ias3byNBvwnLad0AHH7EPYL8A53YZunAVn
'@thumb+ MHPjniwfD1sBxB/2Sm7qGp/QJet7pRZDuLMxfGZU+61gWQDDcePI3t+93iM//AaWyzdmD3US8Cf0wjcm8OX1A4w23/vBMG+nzvUM+yEGsGeDC8U3wmLSAoqIq2w3slhNaOEbxJ4W+Qud9AlShmiOF0iDUBiHCaNF
'@thumb+ +E/7vypU5BfK2i91KQIC7T+MUQVAlbeiVWBYhEY3TgVg5Pmsdwyfcc86HvchCHTxEEnZUUhMUtILoXQawK0H0xSBO4Vw1PmivBq93TpgqIVoIwLobgStB2dMvtUOl9YEWAdvV3vLr3R7G6pWHLWUBwJdqoEgEJQe
'@thumb+ 1JiNf2nRKPLz+cA351ZYDv/TfEF9YDwE6eCbEdEiJ5Jrj9Q2c/EloCsJc7EzxfRatHAvhW3wJ93Q/YShMx+XrN38ulLfyYfqy66PDZXZeQRwDvt/QKAL/fj5f1r6QBKPzezgBnhoMoocEfETFTP4zLD/ej1H4Oth
'@thumb+ MXEbgxBcfJAPZ9K6bHwPlBvPCi7i0ZqyhZWVnPGwyGnXxpCIVCYhCTPqrj5KVvA4lEAsdPnMQO0y5bbm6ujuI3KYWFhZ/xdclsNotLg4/e2/mgbIT9PlU8djznTwM+uFwu8M2IthuVlZWjBPAMX83MfDXj61JVVV
'@thumb+ WA39npkLzDB2UjTfO+TTrE4Q6HA7W1tTcJIEPhWyr9MVpXVzdWVFTk4G3RSjk5OS/RIq9R1mhZWVknNT3N7Y+Tn5VO3dU00iZyBpmznlIURfkHBFA4S8ZSHDwAAAAASUVORK5CYII=
