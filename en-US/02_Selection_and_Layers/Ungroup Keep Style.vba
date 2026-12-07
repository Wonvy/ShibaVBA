'@id ungroup-keep-style
'@name Ungroup Keep Style
'@desc Ungroup selected shapes while preserving their original styles and formatting.
'@author Xiaowan Briefing
'@icon mso:ObjectsUngroup

Option Explicit
Option Base 0

Private Type StyleShapeReflection
    Visible As Boolean  '显示隐藏
    Type As Long  '预设
    transparency As Double '透明度
    size As Double '大小
    blur As Single '模糊
    offset As Double  '距离
End Type

Private Type StyleForeColor
    Type As Long
    ObjectThemeColor As Long
    brightness As Double
    RGB As Long
End Type

Private Type StyleShapeGlow
    Color As Double '颜色
    foreColor As StyleForeColor '颜色
    Radius As Single '大小
    transparency As Double '透明度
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

Sub bt_UnGroup_Stype()
    On Error GoTo hexit
    Dim oSld As slide
    Dim oShp As shape, oShpSub As shape
    Dim oShpR As ShapeRange
    Dim oReflection As StyleShapeReflection
    Dim oGlow As StyleShapeGlow
    Dim oShadow As StyleShapeShadow

    If ActiveWindow.Selection.Type < ppSelectionShapes Then Exit Sub
    If ActiveWindow.Selection.ShapeRange.count <> 1 Then Exit Sub
    
    Set oShpR = ActiveWindow.Selection.ShapeRange
    Set oShp = ActiveWindow.Selection.ShapeRange(1)

    
    If oShp.Type = msoGroup Then
        With oShpR
            '发光
            oGlow.foreColor.Type = .Glow.Color.Type
            If .Glow.Color.Type = msoColorTypeScheme Then
                oGlow.foreColor.ObjectThemeColor = .Glow.Color.ObjectThemeColor
                oGlow.foreColor.brightness = .Glow.Color.brightness
            Else
                oGlow.foreColor.RGB = .Glow.Color.RGB
            End If
            oGlow.Radius = .Glow.Radius
            oGlow.transparency = .Glow.transparency
            
            
            '阴影
            oShadow.Visible = .Shadow.Visible
            If .Shadow.Visible Then
                oShadow.size = .Shadow.size
                oShadow.Type = .Shadow.Type
                oShadow.style = .Shadow.style
                oShadow.transparency = .Shadow.transparency
                oShadow.OffsetX = .Shadow.OffsetX
                oShadow.OffsetY = .Shadow.OffsetY
                oShadow.blur = .Shadow.blur
                oShadow.foreColor.Type = .Shadow.foreColor.Type
                If .Shadow.foreColor.Type = msoColorTypeScheme Then
                    oShadow.foreColor.ObjectThemeColor = .Shadow.foreColor.ObjectThemeColor
                    oShadow.foreColor.brightness = .Shadow.foreColor.brightness
                Else
                    oShadow.foreColor.RGB = .Shadow.foreColor.RGB
                End If
            End If
        End With
        CommandBars.ExecuteMso ("ObjectsUngroup")
    Else
        Exit Sub
    End If
    
    '解组设置样式
    For Each oShpSub In ActiveWindow.Selection.ShapeRange
        With oShpSub
        
            '发光
            If .Glow.Radius > 0 Then
            Else
                If oGlow.Radius > 0 Then
                    .Glow.Radius = oGlow.Radius
                    If oGlow.foreColor.Type = msoColorTypeScheme Then
                        .Glow.Color.ObjectThemeColor = oGlow.foreColor.ObjectThemeColor
                        .Glow.Color.brightness = oGlow.foreColor.brightness
                    Else
                        .Glow.Color.RGB = oGlow.foreColor.RGB
                    End If
                    .Glow.transparency = oGlow.transparency
                End If

            End If
            
            '阴影
            If .Shadow.Visible = msoTrue Then
            Else
                If oShadow.Visible Then
                    .Shadow.Visible = msoTrue
                    If oShadow.Type = -2 Then
                        .Shadow.size = oShadow.size
                        .Shadow.style = oShadow.style
                        .Shadow.blur = oShadow.blur
                        .Shadow.transparency = oShadow.transparency
                        .Shadow.OffsetX = oShadow.OffsetX
                        .Shadow.OffsetY = oShadow.OffsetY
                    Else
                        .Shadow.Type = oShadow.Type
                    End If
                 
                    If oShadow.foreColor.Type = msoColorTypeScheme Then
                        .Shadow.foreColor.ObjectThemeColor = oShadow.foreColor.ObjectThemeColor
                        .Shadow.foreColor.brightness = oShadow.foreColor.brightness
                    Else
                        .Shadow.foreColor.RGB = oShadow.foreColor.RGB
                    End If

                End If
            End If
            
            
            
        End With
    Next

    Exit Sub
hexit:     WriteLog "bt_UnGroup_Stype", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAALrSURBVFhHYxgUwNDQkCUoKE
'@thumb+ gxJiZGGchlhIiSDlxcXCQjIyNVnJ2dhaBCxAGQ5RUVFR+bm5t/ZGVltaekpLglJyd7koITExO9S0tLb3V0dPzMzMxsgRpNHAC5urGx8X9lZeX/o0eP/n/79u3/N2/ekIRfv379v7+//z/QAf+zs7MnQY0mDvj4+H
'@thumb+ ACNbUdOXLk/5cvX/6TC+7du/d/1qxZ54ODg3WhRhMP4uLibCmxHAa2b9++DmokaQAUj6CgpBRs2rRpM9RI0sCoA/A54MePH2+AuWPBgQMHVh48eHDOnz9/nkKlMMCWLVvwpQF2UI4DJnpZKB8BCDjgZERExJSamp
'@thumb+ qnwMS6ecKECV2LFi1ashgNLFy4cGl1dXUnyCx0DCpbcnJyZrW3t/8AlhfXgFayQWyGApAiXA74+fPncWA2XQMqK+bOnfv/8ePHvx49evQdHQPFvz19+vQPyBx0DCpbduzY8R/oCVB58wpoJfEOAIbAg6KiouL58+
'@thumb+ fff/LkCVSUdPD+/fv/W7du/QsMxQyglahFPj4HgMDVq1c37tmz5yiUSza4c+fOH0VFRdLSAAhcvnx5G9D1J6FcssG1a9f+WFtba0KtRQAiHAC0f9QBNHRAdHS0Db7KiKYO8PDw4AUVEsCa7P/nz5+hSlHBzZs3dw
'@thumb+ BLOdo4ICQkRK21tRVcSAB9+f/GjRu/QQph+Pbt23/WrVu3BViQ0MYBoaGhsqDisaGh4R6okDA3N9cAKYJhR0dHLVFRUfn9+/dfhJpDNsDqACgAFY3sECZ2AHTAZag5ZAN8DiAEGEcdMNAOYAC2mi9AzSEbgCojSU
'@thumb+ lJGaiRxANg7vCdPXv2K6ABUKNIB6CSdvXq1X+BnZgaoJGk9cCKi4u3dXZ2/p82bdr/69evo5QTxGBQ2bJmzZr/wKz+v6qq6gPQSLw5DgMAS8o+YHPqPrBltBy9nCAGg/SAfN7S0nIP6Jm9QCNZISYTD5iBmAPCpA
'@thumb+ iAzCDZchoBBgYARTC1dZIS6D0AAAAASUVORK5CYII=
