'@id convert-to-text-placeholder
'@name Convert to Text Placeholder
'@desc Converts the selected shape into a text placeholder and deletes the original shape. [Click] Edit the current layout. [Ctrl+Click] Duplicate the current layout. [Shift+Click] Edit placeholder display text.
'@author Xiaowan Briefing
'@icon mso:SlideThemesGallery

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

Private Str_LoremIpsum As String

Sub bt_ToPlaceholderBody()
    On Error Resume Next
    Dim oSld As slide
    Dim oShp As shape, shp As shape
    Dim picShape As shape, picShape2 As shape
    Dim i As Integer
    Dim oLayout2 As CustomLayout

    If isShiftPressed Then
        If Str_LoremIpsum = "" Then Str_LoremIpsum = "Lorem ipsum dolor sit amet, populo nostrud indoctum mea ad. Nec duis labitur facilisis an, in est natum prodesset consectetuer. Cum tamquam graecis te, eam eu sanctus periculis splendide. Sale paulo minimum in quo."
        Str_LoremIpsum = InputBox("Edit the display text of the text placeholder", "Placeholder Text Settings", Str_LoremIpsum)
        Exit Sub
    End If


    If ActiveWindow.Selection.Type < ppSelectionShapes Then Exit Sub
    Set oSld = ActiveWindow.View.slide
    

    If isCtrlPressed Then
        ' 复制版式
        Dim olayoutName As String
        olayoutName = oSld.CustomLayout.name
        olayoutName = InputBox("Enter a name for the new layout (try to avoid duplicating existing layout names):", "Create Layout", olayoutName & "_" & oSld.SlideID)
        If olayoutName = "" Then Exit Sub
        If G_DoesLayoutExist(olayoutName) Then
            olayoutName = olayoutName & "_" & oSld.SlideID
        End If
        Set oLayout2 = oSld.CustomLayout.Duplicate
        oLayout2.name = olayoutName
    Else
        ' 当前版式
        Set oLayout2 = oSld.CustomLayout
    End If

    
    For Each shp In ActiveWindow.Selection.ShapeRange

            'picShape2
            Set picShape2 = oLayout2.Shapes.AddShape(shp.AutoShapeType, shp.left, shp.top, shp.width, shp.height)
            

            'Adjustments
            If shp.Type = msoAutoShape Then
                For i = 1 To shp.Adjustments.count
                    picShape2.Adjustments(i) = shp.Adjustments(i)
                Next i
            End If

            'Is textbox
            Set picShape = oLayout2.Shapes.AddPlaceholder(ppPlaceholderBody, shp.left, shp.top, shp.width, shp.height)
            With picShape
                 .TextFrame.TextRange.ParagraphFormat.Bullet.Type = shp.TextFrame.TextRange.ParagraphFormat.Bullet.Type
                 
                 Dim textCount As Long
                 textCount = Len(shp.TextFrame.TextRange.Text)
                 If textCount >= 0 Then
                    .TextFrame.TextRange.Text = left(Str_LoremIpsum, textCount)
                 Else
                    .TextFrame.TextRange.Text = " "
                 End If

                 .TextFrame.VerticalAnchor = shp.TextFrame.VerticalAnchor
                 .TextFrame.MarginLeft = shp.TextFrame.MarginLeft
                 .TextFrame.MarginRight = shp.TextFrame.MarginRight
                 .TextFrame.MarginTop = shp.TextFrame.MarginTop
                 .TextFrame.MarginBottom = shp.TextFrame.MarginBottom
                 .TextFrame.Orientation = shp.TextFrame.Orientation
                 .TextFrame.AutoSize = shp.TextFrame.AutoSize

                 .TextFrame.TextRange.Font.NameAscii = shp.TextFrame.TextRange.Font.NameAscii
                 .TextFrame.TextRange.Font.NameFarEast = shp.TextFrame.TextRange.Font.NameFarEast
                 .TextFrame.TextRange.Font.size = shp.TextFrame.TextRange.Font.size
                 .TextFrame.TextRange.Font.Bold = shp.TextFrame.TextRange.Font.Bold
                 .TextFrame.TextRange.Font.Underline = shp.TextFrame.TextRange.Font.Underline
                 .TextFrame.TextRange.Font.Color = shp.TextFrame.TextRange.Font.Color
                 .TextFrame.TextRange.IndentLevel = shp.TextFrame.TextRange.IndentLevel
                 .TextFrame.TextRange.ParagraphFormat.Alignment = shp.TextFrame.TextRange.ParagraphFormat.Alignment
                 .TextFrame.TextRange.ParagraphFormat.TextDirection = shp.TextFrame.TextRange.ParagraphFormat.TextDirection
                 .TextFrame.TextRange.ParagraphFormat.LineRuleAfter = shp.TextFrame.TextRange.ParagraphFormat.LineRuleAfter
                 .TextFrame.TextRange.ParagraphFormat.LineRuleBefore = shp.TextFrame.TextRange.ParagraphFormat.LineRuleBefore
                 .TextFrame.TextRange.ParagraphFormat.LineRuleWithin = shp.TextFrame.TextRange.ParagraphFormat.LineRuleWithin
                 .TextFrame.TextRange.ParagraphFormat.SpaceAfter = shp.TextFrame.TextRange.ParagraphFormat.SpaceAfter
                 .TextFrame.TextRange.ParagraphFormat.SpaceBefore = shp.TextFrame.TextRange.ParagraphFormat.SpaceBefore
                 .TextFrame.TextRange.ParagraphFormat.SpaceWithin = shp.TextFrame.TextRange.ParagraphFormat.SpaceWithin

             End With

            'PasteStyle
            PasteStyle shp, picShape, True
            
            'Rotation
            picShape2.Rotation = shp.Rotation
            picShape.Rotation = shp.Rotation
            
            'MergeShapes
            oLayout2.Shapes.Range(Array(picShape2.name, picShape.name)).MergeShapes msoMergeIntersect, picShape
            shp.Delete
                

    Next shp
     oSld.CustomLayout = oLayout2
hexit:
End Sub

Function G_DoesLayoutExist(layoutName As String) As Boolean
    On Error GoTo hexit
    Dim layoutExists As Boolean
    Dim oLayouts As CustomLayout
    
    layoutExists = False
    With ActivePresentation.slideMaster
        For Each oLayouts In .CustomLayouts
            ' 检查版式名称是否匹配
            If oLayouts.name = layoutName Then
                layoutExists = True
                Exit For
            End If
        Next
    End With
hexit:
    G_DoesLayoutExist = layoutExists
End Function

Private Function PasteStyle(ShpA As shape, ShpB As shape, Optional notext As Boolean = False)
    On Error Resume Next
    Dim i As Long
    With ShpA
        '形状填充
        If .Fill.Visible Then
            ' 有渐变
            If F_HasGradient(ShpA) Then
            Else
                
                If .Fill.foreColor.Type = 2 Then
                    ShpB.Fill.foreColor.ObjectThemeColor = .Fill.foreColor.ObjectThemeColor
                    ShpB.Fill.foreColor.brightness = .Fill.foreColor.brightness
                Else
                    ShpB.Fill.foreColor.RGB = .Fill.foreColor.RGB
                End If
            End If
        End If
        
        ' 轮廓
        If .line.Visible Then
            ShpB.line.Visible = msoTrue
            ShpB.line.Weight = .line.Weight
            ShpB.line.style = .line.style
            ShpB.line.DashStyle = .line.DashStyle
            ShpB.line.InsetPen = .line.InsetPen
            'ShpB.Line.BeginArrowheadLength = .Line.BeginArrowheadLength
            'ShpB.Line.BeginArrowheadStyle = .Line.BeginArrowheadStyle
            'ShpB.Line.BeginArrowheadWidth = .Line.BeginArrowheadWidth
            'ShpB.Line.EndArrowheadLength = .Line.EndArrowheadLength
            'ShpB.Line.EndArrowheadStyle = .Line.EndArrowheadStyle
            'ShpB.Line.EndArrowheadWidth = .Line.EndArrowheadWidth
            

            If .line.foreColor.Type = 2 Then
                ShpB.line.foreColor.ObjectThemeColor = .line.foreColor.ObjectThemeColor
                ShpB.line.foreColor.brightness = .line.transparency
                ShpB.line.transparency = .line.transparency
                ShpB.line.foreColor.RGB = .line.foreColor.RGB
            Else
                ShpB.line.foreColor.RGB = .line.foreColor.RGB
            End If
        Else
            ShpB.line.Visible = msoFalse
        End If
        
        
        '形状阴影
        If .Shadow.Visible Then
            If .Shadow.Type = -2 Then
                ShpB.Shadow.size = .Shadow.size
                ShpB.Shadow.style = .Shadow.style
                ShpB.Shadow.blur = .Shadow.blur
                ShpB.Shadow.transparency = .Shadow.transparency
                ShpB.Shadow.OffsetX = .Shadow.OffsetX
                ShpB.Shadow.OffsetY = .Shadow.OffsetY
            Else
                ShpB.Shadow.Type = .Shadow.Type
            End If
            If .Shadow.foreColor.Type = 2 Then
                ShpB.Shadow.foreColor.ObjectThemeColor = .Shadow.foreColor.ObjectThemeColor
                ShpB.Shadow.foreColor.brightness = .Shadow.foreColor.brightness
            Else
                ShpB.Shadow.foreColor.RGB = .Shadow.foreColor.RGB
            End If
        End If
        
        '形状发光
        If .Glow.Color.Type = 2 Then
            ShpB.Glow.Color.ObjectThemeColor = .Glow.Color.ObjectThemeColor
            ShpB.Glow.Color.brightness = .Glow.Color.brightness
        End If
        ShpB.Glow.Color.RGB = .Glow.Color.RGB
        ShpB.Glow.Radius = .Glow.Radius
        If .Glow.Radius > 0 Then ShpB.Glow.transparency = .Glow.transparency
       
        
        '形状映像
        ShpB.Reflection.Type = .Reflection.Type
        Debug.Print ".Reflection.Type", .Reflection.Type
        If .Reflection.Type Then
            ShpB.Reflection.size = .Reflection.size
            If .Reflection.transparency >= 0 Then ShpB.Reflection.transparency = .Reflection.transparency
            ShpB.Reflection.blur = .Reflection.blur
            If .Reflection.offset >= 0 Then ShpB.Reflection.offset = .Reflection.offset
        End If

        '柔化边缘
        ShpB.SoftEdge.Radius = .SoftEdge.Radius
        
        If notext = True Then Exit Function
        
        '三维格式
        ShpB.ThreeD.Visible = .ThreeD.Visible
        ShpB.ThreeD.BevelBottomDepth = .ThreeD.BevelBottomDepth
        ShpB.ThreeD.BevelBottomInset = .ThreeD.BevelBottomInset
        ShpB.ThreeD.BevelBottomType = .ThreeD.BevelBottomType
        ShpB.ThreeD.BevelTopDepth = .ThreeD.BevelTopDepth
        ShpB.ThreeD.BevelTopInset = .ThreeD.BevelTopInset
        ShpB.ThreeD.BevelTopType = .ThreeD.BevelTopType
        'ShpB.ThreeD.ContourColor.Type = .ThreeD.ContourColor.Type
        If .ThreeD.ContourColor.Type = 2 Then
            ShpB.ThreeD.ContourColor.ObjectThemeColor = .ThreeD.ContourColor.ObjectThemeColor
            ShpB.ThreeD.ContourColor.brightness = .ThreeD.ContourColor.brightness
        End If
        

        ShpB.ThreeD.ExtrusionColorType = .ThreeD.ExtrusionColorType
        If .ThreeD.ExtrusionColor.Type = 2 Then
            ShpB.ThreeD.ExtrusionColor.ObjectThemeColor = .ThreeD.ExtrusionColor.ObjectThemeColor
            ShpB.ThreeD.ExtrusionColor.brightness = .ThreeD.ExtrusionColor.brightness
        End If
        ShpB.ThreeD.ExtrusionColor.RGB = .ThreeD.ExtrusionColor.RGB
        ShpB.ThreeD.LightAngle = .ThreeD.LightAngle

        'If .ThreeD.PresetLighting <> -2 Then ShpB.ThreeD.PresetLighting = .ThreeD.PresetLighting
        Debug.Print ".ThreeD.PresetMaterial ", .ThreeD.PresetMaterial
        If .ThreeD.PresetMaterial = -2 Then
            'ShpB.ThreeD.PresetMaterial = msoMaterialClear
        Else
            'ShpB.ThreeD.PresetMaterial = .ThreeD.PresetMaterial
        End If
        
        'Debug.Print ".ThreeD.ContourWidth1", .ThreeD.ContourWidth
        
        If .ThreeD.Depth = 36 Then
            ShpB.ThreeD.Depth = 0
        Else
            ShpB.ThreeD.Depth = .ThreeD.Depth
        End If
    
        ShpB.ThreeD.ContourColor.RGB = .ThreeD.ContourColor.RGB

        If .ThreeD.Visible Then
            ShpB.ThreeD.SetPresetCamera .ThreeD.PresetCamera
            ShpB.ThreeD.RotationX = .ThreeD.RotationX
            ShpB.ThreeD.RotationY = .ThreeD.RotationY
            ShpB.ThreeD.RotationZ = .ThreeD.RotationZ
            ShpB.ThreeD.FieldOfView = .ThreeD.FieldOfView
            
            ShpB.ThreeD.Perspective = .ThreeD.Perspective
            If .ThreeD.Z >= 0 Then ShpB.ThreeD.Z = .ThreeD.Z
            ShpB.ThreeD.ProjectText = .ThreeD.ProjectText
            
        End If
        ShpB.ThreeD.FieldOfView = .ThreeD.FieldOfView
        
        
        ShpB.ThreeD.ContourWidth = .ThreeD.ContourWidth
        Debug.Print ".ThreeD.ContourWidth2", .ThreeD.ContourWidth

    End With

    Exit Function

End Function

Public Function F_HasGradient(shp As shape) As Boolean
    Dim GradientStopCount As Long
    On Error Resume Next
    GradientStopCount = shp.Fill.GradientStops.count
    On Error GoTo 0
    If GradientStopCount <> 0 Then
        F_HasGradient = True
    Else
        F_HasGradient = False
    End If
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAASYSURBVFhHzVdpT2RVEOWD+g
'@thumb+ sw0YAfdD6JOJH/YEB2wio7AgmbYQuGhJ2AQEKAAYmCLAo9Yd+FccZhVyBsQwMyQAOyS7M2BAcJMBxvVb8JBBS6iaAnOcl7dW+9Oq9u1b3v6fwvYGRk9JqhoeG7+vr67+nq6t4qBe4ZGBi8I4VWg4I3NDTsjo2N/S
'@thumb+ mXy2+V4+Pjh5WVlRMi7Bvq6AJ6enr3JiYmTnBHGBwcnBdhzwRQ6kmdNH7r6OvrmxFhtRMgUofu7m709vbi4OBAst4MWgtYW1uDj48P7OzsYGtri66uLmnkZtBaQEtLCwf38PCAg4MD0tPTpZGbQSsBJycniI+Ph6
'@thumb+ OjIzIzM+Ht7c1cWVmRZmgPrQRMTU3B2dkZ/v7+WFhYQExMDCwtLVFXVyfN0B5aCZDJZDAzM0NGRgbfl5WVwcLCAtHR0Tg6OmKbttBYwP7+PsLCwmBjY4PW1la2TU5OwtXVlbNCnXER1CEDAwMoKSlBbm4uCgsLuX
'@thumb+ toKV9BYwHUclT1gYGB2N7eZhu9dVRUFC8DPfwiyEYZ8vPzQ3h4ONeOlZUVioqKcHp6ynM0FpCVlQVzc3Pk5eVJFjWam5s5K8HBwdjb25OsajQ2NnKbUvborSlL1MKUNaohgkYCVldX2ZHarqamBktLS5ifn8fi4i
'@thumb+ I6Ozvh7u4Oe3v7K/eE4+Nj7O7uIi4ujtuYloagkYCmpiYOQMrd3NyY569dXFw4vRf3hK2tLZSXl3PQgIAA+Pr6wsvLi32HhoZ4zrUCSDn1PgmgNCcnJyMhIQGJiYlMuo+IiOBCpCwtLy+z3/r6OkJDQ1lYTk4OL4
'@thumb+ cIxj6USY0FiJORFZNTR0cH26iAXpGgUCjg6enJRVpfX882CmhiYnJpj0hJSeF5GgsoLi7mIgsKCoJKpZKsl5GUlARra2vExsbyfUVFBUxNTVFdXc33hJ6eHl4yypZGAmgNad2MjY2RnZ3NDv8EOiOoS0gsVfvMzA
'@thumb+ ycnJyYVBupqamIjIxESEgIt21/fz/7XSlgenqaHYl/t9Gch1Kp5POBMtHe3s426grKCAVNS0vjrqG2pbohgYRrl+DfwNHRoXR1GdoJoKI7fSlRFCGbzopRDTEG2mrV4+dBFslLbRC4UkB5vxKflymYP04LU8dXUK
'@thumb+ V/ImiCk4EKjDxXcNXXCU4qxJG8HCWe+L6aGw/w7aMdfJo4wPzhlx20zXyH+Eeugi7oUNReL+DB02WYZMmZD0deAHWR2Ax+W/AtHLdm4+ehURQUFCBfcHj0N2DGGXiio+ZqBBIebuD+Z23M71s2UDOWCk+ZETxkH6
'@thumb+ Fu9JvrBWT+tISPM0aYsmd/ALVfYDPoTUFdHD/NQvegHPn5+cgTHJLPCQGOwGMRnLgSjjjZBj7wbGUWN2+gevRLuJfeh2vph6iVf329gGnlC3RNq5gLqmPx0FEcPmtkvlQqsLmjwtzcHHNHJQTu94mPRpmaB3L8un
'@thumb+ CIxwNK5vzvh1jefY7+hSfMFdXs9QLuApcE0I8JfWjcFcSpuCLCngmgf7WqqqoJ8ccyS+puk8PDw7OlpaVtIuzr6uhnIEV3xUvB/yPo6PwFoZe0w1ZlKkUAAAAASUVORK5CYII=
