'@id unify-text-3d-format
'@name Unify Text 3D Format
'@desc ShibaPPT - Unify Text 3D Format
'@author Xiaowan Briefing
'@icon mso:OutlineShowTextFormatting

Option Explicit
Option Base 0

Private Type StyleForeColor
    Type As Long
    ObjectThemeColor As Long
    brightness As Double
    RGB As Long
End Type

Private Type StyleTextShadow
    Visible As Boolean  '显示隐藏
    Type As Long
    style As Double  '类型
    Color As Double  '颜色
    foreColor As StyleForeColor '颜色
    transparency As Double  '透明度
    size As Double  '大小
    blur As Double  '模糊
    OffsetX As Double '距离
    OffsetY As Double
End Type

Private Type StyleLable
    lable1 As String
    lable2 As String
    lable3 As String
End Type

Private Type StyleTextReflection
    Visible As Boolean  '显示隐藏
    Type As Long  '预设
    transparency As Double '透明度
    size As Double '大小
    blur As Single '模糊
    offset As Double  '距离
End Type

Private Type StyleTextGlow
    Color As Double '颜色
    foreColor As StyleForeColor '颜色
    Radius As Single '大小
    transparency As Double '透明度
End Type

Private Type StyleTextThreeD
    Visible As Boolean  '显示隐藏
    BevelTopDepth As Double '顶部棱台-高度
    BevelTopInset As Double '顶部棱台-宽度
    BevelTopType As Double '顶部棱台-效果 1 为无效果
    BevelBottomDepth As Double '底部棱台-高度
    BevelBottomInset As Double '底部棱台-宽度
    BevelBottomType As Double '底部棱台-效果 1 为无效果
    ExtrusionColor  As StyleForeColor '深度-颜色
    ExtrusionColorType As Double '？深度-类型
    'DebugPrint "深度-类型: " & ExtrusionColorType
    Depth As Double '深度-大小
    ContourColor As StyleForeColor '曲面图-颜色
    ContourWidth As Double '曲面图-大小
    PresetMaterial As Double '材料-效果
    PresetLighting As Double '光源-效果
    LightAngle As Double '光源-角度
End Type

Private Type StyleTextThreeDRotation
    Visible As Boolean '显示隐藏
    PresetCamera As Long '旋转预设
    RotationX As Double 'X旋转
    RotationY As Double 'Y旋转
    RotationZ As Double 'Z旋转
    Perspective As Boolean '启用透视
    FieldOfView As Double '透视
    ProjectText As Boolean '保持文本平面状态
    Z As Single '距底边高度
End Type

Private Type StyleShapeShadow
    Visible As Boolean  '显示隐藏
    Type As Long
    style As Long  '类型
    Color As Double  '颜色
    foreColor As StyleForeColor
    transparency As Double  '透明度
    size As Double  '大小
    blur As Double  '模糊
    OffsetX As Double '距离
    OffsetY As Double
End Type

Private Type StyleShapeReflection
    Visible As Boolean  '显示隐藏
    Type As Long  '预设
    transparency As Double '透明度
    size As Double '大小
    blur As Single '模糊
    offset As Double  '距离
End Type

Private Type StyleShapeGlow
    Color As Double '颜色
    foreColor As StyleForeColor '颜色
    Radius As Single '大小
    transparency As Double '透明度
End Type

Private Type StyleShapeSoftEdge
    Type As Long  '预设
    Radius As Single '大小
End Type

Private Type StyleShapeThreeD
    Visible As Boolean  '显示隐藏
    BevelTopDepth As Double '顶部棱台-高度
    BevelTopInset As Double '顶部棱台-宽度
    BevelTopType As Double '顶部棱台-效果 1 为无效果
    BevelBottomDepth As Double '底部棱台-高度
    BevelBottomInset As Double '底部棱台-宽度
    BevelBottomType As Double '底部棱台-效果 1 为无效果
    ExtrusionColor  As StyleForeColor '深度-颜色
    ExtrusionColorType As Double '？深度-类型
    'DebugPrint "深度-类型: " & ExtrusionColorType
    Depth As Double '深度-大小
    ContourColor As StyleForeColor '曲面图-颜色
    ContourWidth As Double '曲面图-大小
    PresetMaterial As Double '材料-效果
    PresetLighting As Double '光源-效果
    LightAngle As Double '光源-角度
End Type

Private Type StyleShapeThreeDRotation
    Visible As Boolean '显示隐藏
    PresetCamera As Long '旋转预设
    RotationX As Double 'X旋转
    RotationY As Double 'Y旋转
    RotationZ As Double 'Z旋转
    Perspective As Boolean '启用透视
    FieldOfView As Double '透视
    ProjectText As Boolean '保持文本平面状态
    Z As Single '距底边高度
End Type

Private g_TextShadow As StyleTextShadow
Private g_StyleLable As StyleLable
Private g_TextReflection As StyleTextReflection
Private g_TextGlow As StyleTextGlow
Private g_TextThreeD As StyleTextThreeD
Private g_TextThreeDRotation As StyleTextThreeDRotation
Private g_ShapeShadow As StyleShapeShadow
Private g_ShapeReflection As StyleShapeReflection
Private g_ShapeGlow As StyleShapeGlow
Private g_ShapeSoftEdge As StyleShapeSoftEdge
Private g_ShapeThreeD As StyleShapeThreeD
Private g_ShapeThreeDRotation As StyleShapeThreeDRotation

Public Sub Run_bt_Uniform_Text_3DFormat()
    Unite_Style "bt_Uniform_Text_3DFormat"
End Sub

Function Unite_Style(ByVal oType As String)
    On Error GoTo hexit
    Dim oShp As shape
    Dim oShpR As ShapeRange
    Dim oSld As slide
    Dim i As Integer
    Dim oCount As Integer
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then Exit Function
    If ActiveWindow.Selection.ShapeRange.count < 2 Then Exit Function
    oCount = ActiveWindow.Selection.ShapeRange.count
    
    Set oShp = ActiveWindow.Selection.ShapeRange(oCount)
    Set oShpR = ActiveWindow.Selection.ShapeRange
    Select Case oType
        
        Case "bt_Uniform_Text_Shadow" '文字 阴影
            f_SetText_Shadow oShpR, True
        Case "bt_Uniform_Text_Reflection": '文字 映像
            f_SetText_Reflection oShpR, True
        Case "bt_Uniform_Text_Glow" '文字发光
            f_SetText_Glow oShpR, True
        Case "bt_Uniform_Text_3DFormat" '文字 三维样式
            f_SetText_3DFormat oShpR, True
        Case "bt_Uniform_Text_3DRotation" '文字 三维旋转
            f_SetText_3DRotation oShpR, True
        Case "bt_Uniform_Shape_Shadow" '形状阴影
            f_SetShape_Shadow oShpR, True
        Case "bt_Uniform_Shape_Reflection"  '形状 映像
            f_SetShape_Reflection oShpR, True
        Case "bt_Uniform_Shape_Glow" '形状发光
            f_SetShape_Glow oShpR, True
        Case "bt_Uniform_Shape_SoftEdges" '形状-柔化边缘
            f_SetShape_SoftEdges oShpR, True
        Case "bt_Uniform_Shape_3DFormat" '形状 三维样式
            f_SetShape_3DFormat oShpR, True
        Case "bt_Uniform_Shape_3DRotation" '形状 三维旋转
            f_SetShape_3DRotation oShpR, True
    End Select
    
    
    For i = 1 To ActiveWindow.Selection.ShapeRange.count - 1 Step 1
        Set oShp = ActiveWindow.Selection.ShapeRange(i)
        Select Case oType
            Case "bt_Uniform_Text_Shadow" '文字 阴影
                f_SetText_Shadow oShp, False
            Case "bt_Uniform_Text_Reflection": '文字 映像
                f_SetText_Reflection oShp, False
            Case "bt_Uniform_Text_Glow" '文字发光
                f_SetText_Glow oShp, False
            Case "bt_Uniform_Text_3DFormat" '文字 三维样式
                f_SetText_3DFormat oShp, False
            Case "bt_Uniform_Text_3DRotation" '文字 三维旋转
                f_SetText_3DRotation oShp, False
            Case "bt_Uniform_Shape_Shadow" '形状阴影
                f_SetShape_Shadow oShp, False
            Case "bt_Uniform_Shape_Reflection"  '形状 映像
                f_SetShape_Reflection oShp, False
            Case "bt_Uniform_Shape_Glow" '形状发光
                f_SetShape_Glow oShp, False
            Case "bt_Uniform_Shape_SoftEdges" '形状-柔化边缘
                f_SetShape_SoftEdges oShp, False
            Case "bt_Uniform_Shape_3DFormat" '形状 三维样式
                f_SetShape_3DFormat oShp, False
            Case "bt_Uniform_Shape_3DRotation" '形状 三维旋转
                f_SetShape_3DRotation oShp, False
        End Select
        
    Next
    Exit Function
hexit: WriteLog "Unite_Style", Err.Number, Err.Description
End Function

Function f_SetText_Shadow(oShpR As ShapeRange, oSet As Boolean)
    On Error GoTo hexit
    Dim oShp As shape
    If oSet Then
        With oShpR(oShpR.count).TextFrame2.TextRange.Font.Shadow
            If .Visible Then
                g_TextShadow.Visible = .Visible
                g_TextShadow.style = .style
                g_TextShadow.Color = .foreColor
                g_TextShadow.size = .size
                g_TextShadow.transparency = .transparency
                g_TextShadow.blur = .blur
                g_TextShadow.OffsetX = .OffsetX
                g_TextShadow.OffsetY = .OffsetY
            End If
        End With
        g_StyleLable.lable2 = "Copy - Text Shadow"
    Else
        For Each oShp In oShpR
            If oShp.HasTextFrame = msoFalse Then Exit Function
            If g_TextShadow.Visible = True Then
                With oShp.TextFrame2.TextRange.Font.Shadow
                    .Visible = g_TextShadow.Visible
                    .style = g_TextShadow.style
                    .foreColor.RGB = g_TextShadow.Color
                    .transparency = g_TextShadow.transparency
                    .size = g_TextShadow.size
                    .blur = g_TextShadow.blur
                    .OffsetX = g_TextShadow.OffsetX
                    .OffsetY = g_TextShadow.OffsetY
                End With
            Else
                oShp.TextFrame2.TextRange.Font.Shadow.Visible = msoFalse
            End If
            g_StyleLable.lable2 = "Paste - Text Shadow"
        Next
    End If
    Exit Function
hexit:
    g_StyleLable.lable2 = "Failed"
End Function

Function f_SetText_Reflection(oShpR As ShapeRange, oSet As Boolean)
    'On Error GoTo hexit
    Dim oShp As shape
    If oSet Then
        With oShpR(oShpR.count).TextFrame2.TextRange.Font.Reflection
            g_TextReflection.Type = .Type
            g_TextReflection.transparency = .transparency
            g_TextReflection.size = .size
            g_TextReflection.blur = .blur
            g_TextReflection.offset = .offset
            Debug.Print g_TextReflection.Type
        End With
        g_StyleLable.lable2 = "Copy - Text Reflection"
    Else

        For Each oShp In oShpR
            If g_TextReflection.Type = 0 Then
                oShp.TextFrame2.TextRange.Font.Reflection.Type = g_TextReflection.Type
            Else
                With oShp.TextFrame2.TextRange.Font.Reflection
                    .Type = g_TextReflection.Type
                    .transparency = g_TextReflection.transparency
                    .blur = g_TextReflection.blur
                    .size = g_TextReflection.size
                    .offset = g_TextReflection.offset
                End With
            End If
            g_StyleLable.lable2 = "Paste - Text Reflection"
        Next
    End If
    Exit Function
hexit:
    g_StyleLable.lable2 = "Failed"
End Function

Function f_SetText_Glow(oShpR As ShapeRange, oSet As Boolean)
    On Error GoTo hexit
    Dim oShp As shape
    If oSet Then
        With oShpR(oShpR.count).TextFrame2.TextRange.Font.Glow
            g_TextGlow.Color = .Color
            g_TextGlow.transparency = .transparency
            g_TextGlow.Radius = .Radius
        End With
        g_StyleLable.lable2 = "Copy - Text Glow"
    Else
        For Each oShp In oShpR
            If oShp.HasTextFrame = msoFalse Then Exit Function
            With oShp.TextFrame2.TextRange.Font.Glow
                .Color = g_TextGlow.Color
                .Radius = g_TextGlow.Radius
                .transparency = g_TextGlow.transparency
            End With
        Next
        g_StyleLable.lable2 = "Paste - Text Glow"
    End If
    Exit Function
hexit:
    g_StyleLable.lable2 = "Failed"
End Function

Function f_SetText_3DFormat(oShpR As ShapeRange, oSet As Boolean)
    On Error GoTo hexit
    Dim oShp As shape
    If oSet Then
        If oShpR(oShpR.count).HasTextFrame = msoFalse Then
            g_TextThreeD.Visible = False
            Exit Function
        End If
        With oShpR(oShpR.count).TextFrame2.ThreeD
            If .Visible Then
                g_TextThreeD.Visible = True
                g_TextThreeD.PresetMaterial = .PresetMaterial  '材料-效果
                g_TextThreeD.BevelTopDepth = .BevelTopDepth  '顶部棱台-高度
                g_TextThreeD.BevelTopInset = .BevelTopInset '顶部棱台-宽度
                g_TextThreeD.BevelTopType = .BevelTopType  '顶部棱台-效果 1 为无效果
                g_TextThreeD.BevelBottomDepth = .BevelBottomDepth '底部棱台-高度
                g_TextThreeD.BevelBottomInset = .BevelBottomInset  '底部棱台-宽度
                g_TextThreeD.BevelBottomType = .BevelBottomType '底部棱台-效果 1 为无效果
                'Debug.Print .ExtrusionColor.RGB
                'g_TextThreeD.ExtrusionColor = .ExtrusionColor '深度-颜色
                g_TextThreeD.Depth = .Depth '深度-大小
                'g_TextThreeD.ContourColor = .ContourColor '曲面图-颜色
                g_TextThreeD.ContourWidth = .ContourWidth '曲面图-大小
                g_TextThreeD.PresetLighting = .PresetLighting  '光源-效果
                g_TextThreeD.LightAngle = .LightAngle  '光源-角度
            Else
                g_TextThreeD.Visible = False
            End If
        End With
        g_StyleLable.lable2 = "Copy - Text 3D Format"
    Else
        For Each oShp In oShpR
            If oShp.HasTextFrame = msoFalse Then Exit Function
            With oShp.TextFrame2.ThreeD
                .Visible = msoTrue
                .PresetMaterial = g_TextThreeD.PresetMaterial '材料-效果
                .BevelTopType = g_TextThreeD.BevelTopType  '顶部棱台-效果 1 为无效果
                .BevelTopDepth = g_TextThreeD.BevelTopDepth '顶部棱台-高度
                .BevelTopInset = g_TextThreeD.BevelTopInset '顶部棱台-宽度
                .BevelBottomType = g_TextThreeD.BevelBottomType '底部棱台-效果 1 为无效果
                .BevelBottomDepth = g_TextThreeD.BevelBottomDepth '底部棱台-高度
                .BevelBottomInset = g_TextThreeD.BevelBottomInset '底部棱台-宽度
                .Depth = g_TextThreeD.Depth '深度-大小
                ' .ExtrusionColor = msoExtrusion  '深度-颜色
                '.ExtrusionColorType = msoExtrusionColorAutomatic
                'Debug.Print g_TextThreeD.ExtrusionColor
                ' .ContourColor = g_TextThreeD.ContourColor '曲面图-颜色
                .ContourWidth = g_TextThreeD.ContourWidth '曲面图-大小
                .PresetLighting = g_TextThreeD.PresetLighting '光源-效果
                .LightAngle = g_TextThreeD.LightAngle '光源-角度
            End With
            g_StyleLable.lable2 = "Paste - Text 3D Format"
        Next
    End If
    Exit Function
hexit:
    g_StyleLable.lable2 = "Failed"
End Function

Function f_SetText_3DRotation(oShpR As ShapeRange, oSet As Boolean)
    On Error GoTo hexit
    Dim oShp As shape
    If oSet Then
        With oShpR(oShpR.count).TextFrame2.ThreeD
            If .Visible Then
                g_TextThreeDRotation.Visible = .Visible
                g_TextThreeDRotation.RotationX = .RotationX
                g_TextThreeDRotation.RotationY = .RotationY
                g_TextThreeDRotation.RotationZ = .RotationZ
                g_TextThreeDRotation.Perspective = .Perspective
                g_TextThreeDRotation.FieldOfView = .FieldOfView
                g_TextThreeDRotation.ProjectText = .ProjectText
                Debug.Print .ProjectText
                g_TextThreeDRotation.Z = .Z
            Else
                g_TextThreeDRotation.Visible = False
            End If
        End With
        g_StyleLable.lable2 = "Copy - Text 3D Rotation"
    Else
        For Each oShp In oShpR
            If g_TextThreeDRotation.Visible = True Then
                With oShp.TextFrame2.ThreeD
                    .Visible = g_TextThreeDRotation.Visible
                    .RotationX = g_TextThreeDRotation.RotationX
                    .RotationY = g_TextThreeDRotation.RotationY
                    .RotationZ = g_TextThreeDRotation.RotationZ
                    .Perspective = g_TextThreeDRotation.Perspective
                    .FieldOfView = g_TextThreeDRotation.FieldOfView
                    '.ProjectText = 0 bug
                    If str(g_TextThreeDRotation.Z) = "-2.147484E+09" Then
                        .Z = 0
                    Else
                        .Z = g_TextThreeDRotation.Z
                    End If
                End With
            Else
                oShp.TextFrame2.ThreeD.Visible = msoFalse
            End If
            g_StyleLable.lable2 = "Paste - Text 3D Rotation"
        Next
        
    End If
    Exit Function
hexit:
    g_StyleLable.lable2 = "Failed"
End Function

Function f_SetShape_Shadow(oShpR As Variant, oSet As Boolean)
    'oSet False为粘贴样式
    On Error GoTo hexit
    Dim oShp As shape
    If oSet Then
        With oShpR(oShpR.count).Shadow
            If .Visible Then
                g_ShapeShadow.Visible = .Visible
                g_ShapeShadow.style = .style
                g_ShapeShadow.Color = .foreColor
                g_ShapeShadow.size = .size
                g_ShapeShadow.transparency = .transparency
                g_ShapeShadow.blur = .blur
                g_ShapeShadow.OffsetX = .OffsetX
                g_ShapeShadow.OffsetY = .OffsetY
            End If
        End With
        g_StyleLable.lable2 = "Copy - Shape Shadow"
    Else
        For Each oShp In oShpR
            If g_ShapeShadow.Visible = True Then
                With oShp.Shadow
                    .Visible = g_ShapeShadow.Visible
                    .style = g_ShapeShadow.style
                    .foreColor.RGB = g_ShapeShadow.Color
                    .transparency = g_ShapeShadow.transparency
                    .size = g_ShapeShadow.size
                    .blur = g_ShapeShadow.blur
                    .OffsetX = g_ShapeShadow.OffsetX
                    .OffsetY = g_ShapeShadow.OffsetY
                End With
            Else
                oShp.Shadow.Visible = msoFalse
            End If
            g_StyleLable.lable2 = "Paste - Shape Shadow"
        Next
    End If
    Exit Function
hexit:
    g_StyleLable.lable2 = "Failed"
End Function

Function f_SetShape_Reflection(oShpR As ShapeRange, oSet As Boolean)
    On Error GoTo hexit
    Dim oShp As shape
    If oSet Then
        With oShpR(oShpR.count).Reflection
            g_ShapeReflection.Type = .Type
            g_ShapeReflection.transparency = .transparency
            g_ShapeReflection.size = .size
            g_ShapeReflection.blur = .blur
            g_ShapeReflection.offset = .offset
        End With
        g_StyleLable.lable2 = "Copy - Shape Reflection"
    Else
        For Each oShp In oShpR
            If g_ShapeReflection.Type = 0 Then
                oShp.Reflection.Type = g_ShapeReflection.Type
            Else
                With oShp.Reflection
                    .Type = g_ShapeReflection.Type
                    .transparency = g_ShapeReflection.transparency
                    .blur = g_ShapeReflection.blur
                    .size = g_ShapeReflection.size
                    .offset = g_ShapeReflection.offset
                End With
            End If
            g_StyleLable.lable2 = "Paste - Shape Reflection"
        Next
        
    End If
    Exit Function
hexit:
    g_StyleLable.lable2 = "Failed"
End Function

Function f_SetShape_Glow(oShpR As ShapeRange, oSet As Boolean)
    On Error GoTo hexit
    Dim oShp As shape
    If oSet Then
        g_StyleLable.lable2 = "Copy - Shape Glow"
        With oShpR(1).Glow
            g_ShapeGlow.Color = .Color
            g_ShapeGlow.transparency = .transparency
            g_ShapeGlow.Radius = .Radius
        End With
    Else
        For Each oShp In oShpR
            With oShp.Glow
                .Color = g_ShapeGlow.Color
                .Radius = g_ShapeGlow.Radius
                .transparency = g_ShapeGlow.transparency
            End With
            g_StyleLable.lable2 = "Paste - Shape Glow"
        Next
    End If
    Exit Function
hexit:
    g_StyleLable.lable2 = "Failed"
End Function

Function f_SetShape_SoftEdges(oShpR As ShapeRange, oSet As Boolean)
    On Error GoTo hexit
    Dim oShp As shape
    If oSet Then
        With oShpR(oShpR.count).SoftEdge
            g_ShapeSoftEdge.Type = .Type
            g_ShapeSoftEdge.Radius = .Radius
        End With
        g_StyleLable.lable2 = "Copy - Soft Edges"
    Else
        For Each oShp In oShpR
            With oShp.SoftEdge
                .Type = g_ShapeSoftEdge.Type
                .Radius = g_ShapeSoftEdge.Radius
            End With
            g_StyleLable.lable2 = "Paste - Soft Edges"
        Next
    End If
    Exit Function
hexit:
    g_StyleLable.lable2 = "Failed"
End Function

Function f_SetShape_3DFormat(oShpR As ShapeRange, oSet As Boolean)
    On Error GoTo hexit
    Dim oShp As shape
    If oSet Then
        With oShpR(oShpR.count).ThreeD
            If .Visible Then
                g_ShapeThreeD.Visible = .Visible
                g_ShapeThreeD.BevelTopDepth = .BevelTopDepth  '顶部棱台-高度
                g_ShapeThreeD.BevelTopInset = .BevelTopInset '顶部棱台-宽度
                g_ShapeThreeD.BevelTopType = .BevelTopType  '顶部棱台-效果 1 为无效果
                g_ShapeThreeD.BevelBottomDepth = .BevelBottomDepth '底部棱台-高度
                g_ShapeThreeD.BevelBottomInset = .BevelBottomInset  '底部棱台-宽度
                g_ShapeThreeD.BevelBottomType = .BevelBottomType '底部棱台-效果 1 为无效果
                'g_ShapeThreeD.ExtrusionColor = .ExtrusionColor '深度-颜色
                g_ShapeThreeD.ExtrusionColorType = .ExtrusionColorType  '？深度-类型
                'Debug.Print "深度-类型: " & .ExtrusionColorType
                'g_ShapeThreeD.ExtrusionColor = .Depth '深度-大小
                'g_ShapeThreeD.ContourColor = .ContourColor '曲面图-颜色
                g_ShapeThreeD.ContourWidth = .ContourWidth '曲面图-大小
                g_ShapeThreeD.PresetMaterial = .PresetMaterial  '材料-效果
                g_ShapeThreeD.PresetLighting = .PresetLighting  '光源-效果
                g_ShapeThreeD.LightAngle = .LightAngle  '光源-角度
            End If
        End With
        g_StyleLable.lable2 = "Copy - Shape 3D Format"
    Else
        For Each oShp In oShpR
            With oShp.ThreeD
                .Visible = g_ShapeThreeD.Visible
                .BevelTopDepth = g_ShapeThreeD.BevelTopDepth '顶部棱台-高度
                .BevelTopInset = g_ShapeThreeD.BevelTopInset '顶部棱台-宽度
                .BevelTopType = g_ShapeThreeD.BevelTopType  '顶部棱台-效果 1 为无效果
                .BevelBottomDepth = g_ShapeThreeD.BevelBottomDepth '底部棱台-高度
                .BevelBottomInset = g_ShapeThreeD.BevelBottomInset '底部棱台-宽度
                .BevelBottomType = g_ShapeThreeD.BevelBottomType '底部棱台-效果 1 为无效果
                '.ExtrusionColorType = g_ShapeThreeD.ExtrusionColorType '？深度-类型
                '  .ExtrusionColor = g_ShapeThreeD.ExtrusionColor '深度-颜色
                '.Depth = g_ShapeThreeD.ExtrusionColor '深度-大小
                '      .ContourColor = g_ShapeThreeD.ContourColor '曲面图-颜色
                .ContourWidth = g_ShapeThreeD.ContourWidth '曲面图-大小
                .PresetMaterial = g_ShapeThreeD.PresetMaterial '材料-效果
                .PresetLighting = g_ShapeThreeD.PresetLighting '光源-效果
                .LightAngle = g_ShapeThreeD.LightAngle '光源-角度
            End With
            g_StyleLable.lable2 = "Paste - Shape 3D Format"
        Next
    End If
    Exit Function
hexit:
    g_StyleLable.lable2 = "Failed"
End Function

Function f_SetShape_3DRotation(oShpR As ShapeRange, oSet As Boolean)
    On Error GoTo hexit
    Dim oShp As shape
    If oSet Then
        With oShpR(oShpR.count).ThreeD
            If .Visible Then
                g_ShapeThreeDRotation.Visible = .Visible
                g_ShapeThreeDRotation.PresetCamera = .PresetCamera
                g_ShapeThreeDRotation.RotationX = .RotationX
                g_ShapeThreeDRotation.RotationY = .RotationY
                g_ShapeThreeDRotation.RotationZ = .RotationZ
                g_ShapeThreeDRotation.Perspective = .Perspective
                g_ShapeThreeDRotation.FieldOfView = .FieldOfView
                g_ShapeThreeDRotation.ProjectText = .ProjectText
                g_ShapeThreeDRotation.Z = .Z
            Else
                g_ShapeThreeDRotation.Visible = False
            End If
        End With
        g_StyleLable.lable2 = "Copy - Shape 3D Rotation"
    Else
        For Each oShp In oShpR
            If g_ShapeThreeDRotation.Visible = True Then
                With oShp.ThreeD
                    .Visible = g_ShapeThreeDRotation.Visible
                    .RotationX = g_ShapeThreeDRotation.RotationX
                    .RotationY = g_ShapeThreeDRotation.RotationY
                    .RotationZ = g_ShapeThreeDRotation.RotationZ
                    .Perspective = g_ShapeThreeDRotation.Perspective
                    .ProjectText = g_ShapeThreeDRotation.ProjectText
                    .FieldOfView = g_ShapeThreeDRotation.FieldOfView
                    If str(g_ShapeThreeDRotation.Z) = "-2.147484E+09" Then
                        .Z = 0
                    Else
                        .Z = g_ShapeThreeDRotation.Z
                    End If
                End With
            Else
                oShp.ThreeD.Visible = msoFalse
            End If
            g_StyleLable.lable2 = "Paste - Shape 3D Rotation"
        Next
    End If
    Exit Function
hexit:
    g_StyleLable.lable2 = "Failed"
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAATYSURBVFhHzVZtTJtVFG6Ybj
'@thumb+ FEJwYyo6iJ+wP7s2FgdAzLXtquLaVftEChpd8VWmgLLVtwlQJCZbAR3CLiBoQCm1/biFTEyXAu8yNL9sMsRqeJOj+iiYaEGfCPyfJ6zrsLoeOy8hX0SW7e3ueee59zzj333vL+1xAIBE9KJJJdDMM8S6jNQ3Z2dl
'@thumb+ JZWdm3Vqv1jtFonFEqlXvI0OZAp9NpHQ4Ha7PZ2MrKSra8vLyVDG0OIPoLTqeTraiouARZYCEL3xQWFj5EhteMrKysh2Uy2Q7SpQOi32k2m2dBfFqlUuXB92e73c5qNBoRMVkT5HL5oyUlJcfVanUWoegoLS0NuN
'@thumb+ 1uTPsY9iH6werqalav1/dyBmsABLIdxLshODWhlsUWEPyiqqqKBWMbEhC5FrfDYDD8zufzUzirVYBE3l1UVKQi1PJQKBQ5FosF935GJBI9hVxmZuZj4NQvWIyQBRNnuEIQ8VchiLiRcwChbkw3FOEQoTjAIl3Iw7
'@thumb+ ZMECouVi2OZx8c+JFU/7Xi4uLTsEA/bEUfCF/FQjSZTLNSqTSdTFkWKA61tCD+tMSzVVg36EnLcydyBjSAkA7PPTasgZqamoXmcrk4Hp0DsyNkChXz4mC3EHlB6P3TsuDobzxexgOEWgrY33MoBMV2HW4+CzY4Ml
'@thumb+ b8QgGZISuX0TH4fglX9FYyLQY0cVlwrKO4+zorPTL6HXQT7rL3ACbshPTOYKFptVoHoWMAzsgxC3gx0e4Emrg0GG3RdFxli459Dg6c/xoougMQfcjj8WB0f8MeUx+fjIyMR6BGbvl8PizGYUJzoKYdxNVHr7Cq8C
'@thumb+ UWnbifAwkweRCK7CYs8DrhqIDxRsjATSjOKXgttyNHFW+MtihevviPonXytrL1o7gOILA4ttz9GRdoxxUTET8RI9403ljY8uEfjC9SAcX3veqVyytyYNWgijdGg/LmiTlJwzv8xCfSkwoax2ZV4Y833gGaOOMdqJ
'@thumb+ U3j98W+UfysS/0DO0pbP7gjrItfg2sCjTxA74BT0FofE5cPyImFB4/Rtk6ySrbJjfOAZp4vq/fLAtFf831nBIQioPo0FmZKjzFohMb4gBNPM87YNB0fspCsU0LA8PD4vqz50H4gihw5pw0+N4N3H84Det3gLrn/o
'@thumb+ ge0v6nuOHdBsbb5xT5hwPzLb9u0C8NjsJpmJhWtk2tzwGauKg2UoxRM/4RPaFo2FYQiv6gbv9k7Q5Q97wuooaF44nz0mX1O+Sh6K01O4DicOOdXCwucPfK4Jz/Jao/Q30vYpGWCPfC4gx8RQbiA8XhfYgV951SqN
'@thumb+ uvzELqLxLqvsgPDB+GIzinwnsA3gTMBi81dRsZXh7w1CZz4uTPBBOIPCc+/HYPXij6125gxf8kDrypTT9Yl8RNWITd2heTn3ed2Cc69FYYo9Z1XeOiL+r8jHsRJS+N9glcPWnEfCnwnYe0t8CTrCEUL9d5UigMDL
'@thumb+ ngprPkunoMjK/fmufuNadJnI8TkwXsUvlT99u7ysDGccDbZ8qrecMw3xhPv1FYG3HmWDpyiflSQMofBCeeIV1e+kF70l5T+AW+9ahtb0Wbdb7xLe32fbbjXmiBe5o3x9bp4JvDMfbzDccyy5tLyPIrgEaTsNsaTu
'@thumb+ Ybm1L2w3e9jW88lpKta1qydf8ReLx/AQkFj4+fwYqWAAAAAElFTkSuQmCC
