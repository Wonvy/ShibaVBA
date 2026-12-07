'@id split-into-characters
'@name Split into Characters
'@desc Split the text in selected shapes into individual single-character text boxes.
'@author Xiaowan Briefing
'@icon mso:TextDialog

Option Explicit
Option Base 0

Private Type StyleTextFillGradient
    Visible As Boolean  '显示隐藏
    oGradientStyle As Integer
    oPresetGradientType As Integer
    oVariant As Integer
    oArrGradient As Variant
End Type

Private Type StyleForeColor
    Type As Long
    ObjectThemeColor As Long
    brightness As Double
    RGB As Long
End Type

Private Type StyleTextFill
    Visible As Boolean  '显示隐藏
    foreColor As StyleForeColor  '颜色
    transparency As Double  '透明度
    Type As Long
    ObjectThemeColor As Long
    brightness As Double
    RGB As Long
    FillForeColor As Double  '文字填充颜色
    FillTransparency As Double  '文字填充透明度
    LineForeColor As StyleForeColor  '文字轮廓颜色
    LineTransparency As Double  '文字轮廓透明度
    LineWeight As Double  '轮廓粗细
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

Private Type StyleTextGlow
    Color As Double '颜色
    foreColor As StyleForeColor '颜色
    Radius As Single '大小
    transparency As Double '透明度
End Type

Private Type StyleTextReflection
    Visible As Boolean  '显示隐藏
    Type As Long  '预设
    transparency As Double '透明度
    size As Double '大小
    blur As Single '模糊
    offset As Double  '距离
End Type

Sub bt_TextSplitCharacter()
    On Error GoTo hexit
    Dim oSld As slide
    Dim oShp As shape
    Dim oRng As TextRange2
    
    Dim oCount As Long, i As Long

    If ActiveWindow.Selection.Type < ppSelectionShapes Then Exit Sub
    
    Set oSld = ActiveWindow.Selection.SlideRange(1)
    Set oShp = ActiveWindow.Selection.ShapeRange(1)
    
    With oShp
        If .HasTextFrame Then
            If Len(.TextFrame.TextRange.Text) = 0 Then Exit Sub
            For oCount = 1 To .TextFrame.TextRange.Characters.count
                Set oRng = .TextFrame2.TextRange.Characters(oCount)
                With oShp.Duplicate
                
                    '.TextFrame.TextRange.Font.Color.RGB = oRng.Font.Color
                    .TextFrame.TextRange.Font.size = oRng.Font.size
                    .TextFrame.TextRange.Font.Bold = oRng.Font.Bold
                    .TextFrame.TextRange.Font.name = oRng.Font.name
                    .TextFrame.TextRange.Font.NameFarEast = oRng.Font.NameFarEast
                    .left = oRng.BoundLeft - .TextFrame.MarginLeft
                    
                    .TextFrame.TextRange.Text = oRng.TrimText
                    FontStyle_Fill oRng.Font, .TextFrame2.TextRange.Font
                    FontStyle_Shadow oRng.Font, .TextFrame2.TextRange.Font
                    FontStyle_Glow oRng.Font, .TextFrame2.TextRange.Font
                    FontStyle_Reflection oRng.Font, .TextFrame2.TextRange.Font
                    
                    .top = oRng.BoundTop - .TextFrame.MarginTop
                    '.top = oRng.BoundTop + oRng.BoundHeight - .height
                    .Tags.add "Split", "y"
                    .width = oRng.BoundWidth
                    .height = oRng.BoundHeight
                End With
            Next
        End If
        
    End With
    
    oShp.Visible = msoFalse
    
    For i = oSld.Shapes.count To 1 Step -1
        With oSld.Shapes(i)
            If .Tags("Split") = "y" Then
                .Select msoFalse
                .Tags.Delete ("Split")
            End If
        End With
    Next

    Exit Sub
hexit:     WriteLog "bt_TextSplitCharacter", Err.Number, Err.Description
End Sub

Function FontStyle_Fill(ByVal oFont1 As Font2, Optional ByVal oFont2 As Font2)
    On Error GoTo hexit
    Dim oTextFillGradient As StyleTextFillGradient
    Dim oTextFill As StyleTextFill
    Dim i As Long
    '拷贝文字填充和渐变
    
    With oFont1
        oTextFill.Visible = .Fill.Visible
        oTextFillGradient.Visible = HasFontGradient(oFont1)
        If oTextFillGradient.Visible Then  '渐变
            With .Fill
                oTextFillGradient.oGradientStyle = .GradientStyle
                oTextFillGradient.oVariant = .GradientVariant
                oTextFillGradient.oPresetGradientType = .PresetGradientType
                ReDim oTextFillGradient.oArrGradient(1 To .GradientStops.count, 1 To 8)
                For i = 1 To .GradientStops.count
                    With .GradientStops(i)
                        oTextFillGradient.oArrGradient(i, 1) = .Color.Type
                        If .Color.Type = 2 Then
                            oTextFillGradient.oArrGradient(i, 2) = .Color.ObjectThemeColor
                            oTextFillGradient.oArrGradient(i, 3) = .Color.brightness
                        End If
                        oTextFillGradient.oArrGradient(i, 4) = .Color.RGB
                        oTextFillGradient.oArrGradient(i, 5) = .Position
                        oTextFillGradient.oArrGradient(i, 6) = .transparency
                    End With
                Next
            End With
        Else '填充
            With .Fill
                oTextFill.foreColor.Type = .foreColor.Type
                If .foreColor.Type = 2 Then
                    oTextFill.foreColor.ObjectThemeColor = .foreColor.ObjectThemeColor
                    oTextFill.foreColor.brightness = .foreColor.brightness
                End If
                oTextFill.foreColor.RGB = .foreColor.RGB
                oTextFill.transparency = .transparency
            End With
        End If
    End With
    

    
    '粘贴文字填充或渐变
     If oTextFillGradient.Visible Then  '渐变
        With oFont2.Fill
         
            .OneColorGradient oTextFillGradient.oGradientStyle, oTextFillGradient.oVariant, 1
            '.OneColorGradient oTextFillGradient.oGradientStyle, oTextFillGradient.oVariant, 1
            With .GradientStops(1)
                If oTextFillGradient.oArrGradient(1, 1) = 2 Then
                    .Color.ObjectThemeColor = oTextFillGradient.oArrGradient(1, 2)
                    .Color.brightness = oTextFillGradient.oArrGradient(1, 3)
                Else
                    .Color.RGB = oTextFillGradient.oArrGradient(1, 4)
                End If
                .Position = oTextFillGradient.oArrGradient(1, 5)
                .transparency = oTextFillGradient.oArrGradient(1, 6)
            End With
            
            With .GradientStops(2)
                If oTextFillGradient.oArrGradient(2, 1) = 2 Then
                    .Color.ObjectThemeColor = oTextFillGradient.oArrGradient(2, 2)
                    .Color.brightness = oTextFillGradient.oArrGradient(2, 3)
                Else
                    .Color.RGB = oTextFillGradient.oArrGradient(2, 4)
                End If
                .Position = oTextFillGradient.oArrGradient(2, 5)
                .transparency = oTextFillGradient.oArrGradient(2, 6)
            End With
            
            For i = 3 To UBound(oTextFillGradient.oArrGradient) Step 1
                .GradientStops.Insert oTextFillGradient.oArrGradient(i, 4), oTextFillGradient.oArrGradient(i, 5), oTextFillGradient.oArrGradient(i, 6)
                With .GradientStops(i)
                    If oTextFillGradient.oArrGradient(i, 1) = 2 Then
                        .Color.ObjectThemeColor = oTextFillGradient.oArrGradient(i, 2)
                        .Color.brightness = oTextFillGradient.oArrGradient(i, 3)
                    Else
                        .Color.RGB = oTextFillGradient.oArrGradient(i, 4)
                    End If
                End With
            Next
        End With
    Else
        With oFont2.Fill
            If oTextFill.foreColor.Type = 2 Then
                .foreColor.ObjectThemeColor = oTextFill.foreColor.ObjectThemeColor
                .foreColor.brightness = oTextFill.foreColor.brightness
            Else
                .foreColor.RGB = oTextFill.foreColor.RGB
            End If
        End With
    End If
    Exit Function
hexit: WriteLog "FontStyle_Fill", Err.Number, Err.Description
End Function

Function FontStyle_Shadow(ByVal oFont1 As Font2, Optional ByVal oFont2 As Font2)
    On Error GoTo hexit
    Dim oTextShadow As StyleTextShadow
    With oFont1
        oTextShadow.Visible = .Shadow.Visible
        oTextShadow.Type = .Shadow.Type
        oTextShadow.style = .Shadow.style
        oTextShadow.blur = .Shadow.blur
        oTextShadow.foreColor.Type = .Shadow.foreColor.Type
        If .Shadow.foreColor.Type = 2 Then
            oTextShadow.foreColor.ObjectThemeColor = .Shadow.foreColor.ObjectThemeColor
            oTextShadow.foreColor.brightness = .Shadow.foreColor.brightness
        End If
        oTextShadow.foreColor.RGB = .Shadow.foreColor.RGB
        oTextShadow.size = .Shadow.size
        oTextShadow.transparency = .Shadow.transparency
        oTextShadow.OffsetX = .Shadow.OffsetX
        oTextShadow.OffsetY = .Shadow.OffsetY
    End With
    
    With oFont2
        .Shadow.Visible = oTextShadow.Visible
        If .Shadow.Visible Then
            If oTextShadow.Type = -2 Then
                .Shadow.size = oTextShadow.size
                .Shadow.style = oTextShadow.style
                .Shadow.blur = oTextShadow.blur
                .Shadow.transparency = oTextShadow.transparency
                .Shadow.OffsetX = oTextShadow.OffsetX
                .Shadow.OffsetY = oTextShadow.OffsetY
            Else
                .Shadow.Type = oTextShadow.Type
            End If
            If oTextShadow.foreColor.Type = 2 Then
                .Shadow.foreColor.ObjectThemeColor = oTextShadow.foreColor.ObjectThemeColor
                .Shadow.foreColor.brightness = oTextShadow.foreColor.brightness
            Else
                .Shadow.foreColor.RGB = oTextShadow.foreColor.RGB
            End If
        End If
    End With
    
    Exit Function
hexit:     WriteLog "FontStyle_Shadow", Err.Number, Err.Description
End Function

Function FontStyle_Glow(ByVal oFont1 As Font2, Optional ByVal oFont2 As Font2)
    On Error GoTo hexit
    Dim oTextGlow As StyleTextGlow
    With oFont1
        oTextGlow.foreColor.Type = .Glow.Color.Type
        If .Glow.Color.Type = 2 Then
            oTextGlow.foreColor.ObjectThemeColor = .Glow.Color.ObjectThemeColor
            oTextGlow.foreColor.brightness = .Glow.Color.brightness
        End If
        oTextGlow.foreColor.RGB = .Glow.Color.RGB
        oTextGlow.Radius = .Glow.Radius
        oTextGlow.transparency = .Glow.transparency
    End With
    
    With oFont2
        If oTextGlow.Radius > 0 Then
            If oTextGlow.foreColor.Type = 2 Then
                .Glow.Color.ObjectThemeColor = oTextGlow.foreColor.ObjectThemeColor
                .Glow.Color.brightness = oTextGlow.foreColor.brightness
            Else
                .Glow.Color.RGB = oTextGlow.foreColor.RGB
            End If
            .Glow.Radius = oTextGlow.Radius
            .Glow.transparency = oTextGlow.transparency
        End If
    End With

    Exit Function
hexit: WriteLog "FontStyle_Glow", Err.Number, Err.Description
End Function

Function FontStyle_Reflection(ByVal oFont1 As Font2, Optional ByVal oFont2 As Font2)
    On Error GoTo hexit
    Dim oTextReflection As StyleTextReflection
    With oFont1
        oTextReflection.Type = .Reflection.Type
        oTextReflection.size = .Reflection.size
        oTextReflection.transparency = .Reflection.transparency
        oTextReflection.blur = .Reflection.blur
        oTextReflection.offset = .Reflection.offset
        
    End With

    With oFont2
        If oTextReflection.Type = 0 Then
            .Reflection.Type = 0
        Else
            .Reflection.size = oTextReflection.size
            .Reflection.transparency = oTextReflection.transparency
            .Reflection.blur = oTextReflection.blur
            .Reflection.offset = oTextReflection.offset
        End If
    End With
    
    Exit Function
hexit: WriteLog "FontStyle_Reflection", Err.Number, Err.Description
End Function

Function HasFontGradient(ByVal oFont As Font2) As Boolean
    Dim GradientStopCount As Long
    On Error Resume Next
    GradientStopCount = oFont.Fill.GradientStops.count
    On Error GoTo 0
    If GradientStopCount <> 0 Then
        HasFontGradient = True
    Else
        HasFontGradient = False
    End If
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAALESURBVFhH7VZJa1NhFI0FrY
'@thumb+ YiqZvQEG0oGkUiIYuQgWSRAUMGyDzPc36BiFaEbgQRXSiKP0FcuRFdKEVUBLUWXFgURESoonShoRYjPM99vQHBtGLzXkHIgct7ufcbzj33ft+LYoQR/meMw/awjZFj2+ByuZzRaPReIpFYJAuFQqfgJkLbg0gkcr
'@thumb+ 7ZbAqtVkvodDpCLpdbMplMMxyWF3a7fapYLD6s1WpCqVQSqtUqPXupVCrHQ+SFx+NJYcNv5XJ5Dc8l2BqRQSluILxrfZR82JlOp6+Q/Nh4GUrMwRYbjYaQz+ffud3uYzxOHqD5jhYKhVdEAHV/FovFDoDIZSJQqV
'@thumb+ R+JJPJEzxUHiDLKjYS6w7JL5APJLIgsUokoMYdm802IQ6WAROQ/yZv1AUBLznRlDP4/ZRUwXPZ5/MdF0dLDZx1Ezb4SAQg/wO9Xj/FIUU2m71KjUiG2Dl2SwtkfJLkr9fr1HCzcO1Yj4jkYijDCqmAHnlkNBqnOS
'@thumb+ QNdDrdXsg/zzJ/CofDDg6JMBgMqkwm85jL8z0YDCY4JA0CgYAP5/4z3XzY4LZKpdoP9+7fDVfzpb5CVBL4pLuaUVdxcb71vuC4vUD3L8D6zwVI/x4kxT7A+xv4DvP04WCxWKaR9RPKjEiQzO12+w8jPxGkMSDyEy
'@thumb+ QbvMRwwIcnj6y7RADPt/F4fA5H7bTf75/tG/1Gmc4g8/tEglRAT9zSarVDl2Eci16n7GhRbH6N/QOB2seQfY/GguwHkDdzaGvAJWPEkXtNBLDgVyyY5NBAoFwHMf45l6uHxjzLoa0BGXVIUiKAhV/Sp5hDG2EMil
'@thumb+ 0kAjQH7/MgNcmxf4NSqdyHy+cuLUYk0NUk/1//eiHrOE7NKs0D6a7X691UtQ2hVquVVqs15HQ6cw6HI2M2mw9xaFNoNJpJfJCCmJOnufindIRDI4wwwgAoFL8AR21Anko1gOoAAAAASUVORK5CYII=
