'@id random-shape-fill-color
'@name Random Shape Fill Color
'@desc ShibaPPT - Random Shape Fill Color
'@author Xiaowan Briefing
'@icon mso:ShapeFillColorPicker

Option Explicit
Option Base 0

Public Sub Run_bt_Random_ShapeFillColor()
    mu_random "bt_Random_ShapeFillColor"
End Sub

Sub mu_random(controlTag As String)
    On Error GoTo hexit
    Dim oSld As slide
    Dim oShp As shape
    Dim oShpFirst As shape
    Dim r, G, b As Integer
    Dim i, oCount As Integer
    Dim sWidth, Bwidth, sHeight, Bheight, s_top, b_Top, s_left, b_left As Integer
    
    Dim oCenterX, oCenterY As Double
    
    If ActiveWindow.Selection.Type = ppSelectionNone Then Exit Sub
    oCount = ActiveWindow.Selection.ShapeRange.count
    
    Select Case controlTag
        
        ' 形状填充 -----------------------
        Case "bt_Random_ShapeFillColor"
            For Each oShp In ActiveWindow.Selection.ShapeRange
                r = Int(Rnd() * (255 - 0 + 1) + 0)
                G = Int(Rnd() * (255 - 0 + 1) + 0)
                b = Int(Rnd() * (255 - 0 + 1) + 0)
                With oShp
                    If .Fill.Visible = msoTrue Then
                        .Fill.foreColor.RGB = RGB(r, G, b)
                    End If
                End With
            Next
            
            ' 形状轮廓 -----------------------
        Case "bt_Random_ShapeLineColor"
            For Each oShp In ActiveWindow.Selection.ShapeRange
                r = Int(Rnd() * (255 - 0 + 1) + 0)
                G = Int(Rnd() * (255 - 0 + 1) + 0)
                b = Int(Rnd() * (255 - 0 + 1) + 0)
                With oShp
                    If .line.Visible = msoTrue Then
                        .line.foreColor.RGB = RGB(r, G, b)
                    End If
                End With
            Next
            
            ' 文字填充 -----------------------
        Case "bt_Random_TextFillColor"
            For Each oShp In ActiveWindow.Selection.ShapeRange
                With oShp
                    If .HasTextFrame Then
                        r = Int(Rnd() * (255 - 0 + 1) + 0)
                        G = Int(Rnd() * (255 - 0 + 1) + 0)
                        b = Int(Rnd() * (255 - 0 + 1) + 0)
                        .TextFrame.TextRange.Font.Color.RGB = RGB(r, G, b)
                    End If
                End With
            Next
            
            ' 文字轮廓 -----------------------
        Case "bt_Random_TextLineColor"
            For Each oShp In ActiveWindow.Selection.ShapeRange
                r = Int(Rnd() * (255 - 0 + 1) + 0)
                G = Int(Rnd() * (255 - 0 + 1) + 0)
                b = Int(Rnd() * (255 - 0 + 1) + 0)
                With oShp
                    If .line.Visible = msoTrue Then
                        .line.foreColor.RGB = RGB(r, G, b)
                    End If
                End With
            Next
            
            
            
            ' 大小 -----------------------
        Case "bt_Random_Size"
            
            If oCount > 1 Then
                
                Set oShpFirst = ActiveWindow.Selection.ShapeRange(1)
                With oShpFirst
                    sWidth = Int(.width)
                    Bwidth = Int(.width)
                    sHeight = Int(.height)
                    Bheight = Int(.height)
                    s_top = Int(.top)
                    b_Top = Int(.top)
                    s_left = Int(.left)
                    b_left = Int(.left)
                End With
                
                For i = 2 To oCount
                    With ActiveWindow.Selection.ShapeRange(i)
                        If .width < sWidth Then: sWidth = .width
                        If .width > Bwidth Then: Bwidth = .width
                        If .height < sHeight Then: sHeight = .height
                        If .height > Bheight Then: Bheight = .height
                    End With
                Next
                
                For Each oShp In ActiveWindow.Selection.ShapeRange
                    With oShp
                        .LockAspectRatio = msoTrue
                        oCenterX = .left + .width / 2
                        oCenterY = .top + .height / 2
                        .width = Int(Rnd() * (Bwidth - sWidth + 1) + sWidth)
                        .height = Int(Rnd() * (Bheight - sHeight + 1) + sHeight)
                        .left = oCenterX - .width / 2
                        .top = oCenterY - .height / 2
                    End With
                Next
            End If
            
            ' 宽 -----------------------
        Case "bt_Random_Width"
            If oCount > 1 Then
                Set oShpFirst = ActiveWindow.Selection.ShapeRange(1)
                With oShpFirst
                    sWidth = Int(.width)
                    Bwidth = Int(.width)
                    sHeight = Int(.height)
                    Bheight = Int(.height)
                    s_top = Int(.top)
                    b_Top = Int(.top)
                    s_left = Int(.left)
                    b_left = Int(.left)
                End With
                
                For i = 2 To oCount
                    With ActiveWindow.Selection.ShapeRange(i)
                        If .width < sWidth Then: sWidth = .width
                        If .width > Bwidth Then: Bwidth = .width
                        If .height < sHeight Then: sHeight = .height
                        If .height > Bheight Then: Bheight = .height
                    End With
                Next
                
                For Each oShp In ActiveWindow.Selection.ShapeRange
                    With oShp
                        .LockAspectRatio = msoFalse
                        oCenterX = .left + .width / 2
                        oCenterY = .top + .height / 2
                        .height = Int(Rnd() * (Bheight - sHeight + 1) + sHeight)
                        .top = oCenterY - .height / 2
                    End With
                Next
            End If
            
            ' 高 -----------------------
        Case "bt_Random_Height"
            If oCount > 1 Then
                Set oShpFirst = ActiveWindow.Selection.ShapeRange(1)
                With oShpFirst
                    sWidth = Int(.width)
                    Bwidth = Int(.width)
                    sHeight = Int(.height)
                    Bheight = Int(.height)
                    s_top = Int(.top)
                    b_Top = Int(.top)
                    s_left = Int(.left)
                    b_left = Int(.left)
                End With
                
                For i = 2 To oCount
                    With ActiveWindow.Selection.ShapeRange(i)
                        If .width < sWidth Then: sWidth = .width
                        If .width > Bwidth Then: Bwidth = .width
                        If .height < sHeight Then: sHeight = .height
                        If .height > Bheight Then: Bheight = .height
                    End With
                Next
                
                For Each oShp In ActiveWindow.Selection.ShapeRange
                    With oShp
                        .LockAspectRatio = msoFalse
                        oCenterX = .left + .width / 2
                        oCenterY = .top + .height / 2
                        .width = Int(Rnd() * (Bwidth - sWidth + 1) + sWidth)
                        .left = oCenterX - .width / 2
                    End With
                Next
            End If
            
            ' 位置
        Case "bt_Random_Position"
            If oCount > 1 Then
                Set oShpFirst = ActiveWindow.Selection.ShapeRange(1)
                With oShpFirst
                    sWidth = Int(.width)
                    Bwidth = Int(.width)
                    sHeight = Int(.height)
                    Bheight = Int(.height)
                    s_top = Int(.top)
                    b_Top = Int(.top)
                    s_left = Int(.left)
                    b_left = Int(.left)
                End With
                
                For i = 2 To oCount
                    With ActiveWindow.Selection.ShapeRange(i)
                        If .top < s_top Then: s_top = .top
                        If .top > b_Top Then: b_Top = .top
                        If .left < s_left Then: s_left = .left
                        If .left > b_left Then: b_left = .left
                    End With
                Next
                
                For Each oShp In ActiveWindow.Selection.ShapeRange
                    With oShp
                        .left = Int(Rnd() * (b_left - s_left + 1) + s_left)
                        .top = Int(Rnd() * (b_Top - s_top + 1) + s_top)
                    End With
                Next
            End If
            
            
    End Select
    
hexit:
End Sub

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAM2SURBVFhH7ZdrSFNhGMdnXi
'@thumb+ AoiIjID/mhQlbfVjOopTLMszbnJYXpHEpDptORVMSYayJGGXYZuM3EXbC5pCVOLdQZswvhdB8ixUaD9c2+dTUNR9Z4e898JpuXzTlOEPiDcc7z7D3P//88L+8Zo/1XiMXifZWVlfkCgaC0oqKiQCKRHICvqKe6uv
'@thumb+ pgbW3t5bq6upMymSwVf05IpdIrOD4MS6gFGxBhA3QIA/D5/P14KiIIqaWoqEjEYDCSIAyAxVlVVVXXIaQWgiCEaWlpKRDSRCJRtsvl+mG1Wj9hY2GToQQulyuk0+nJ5L1QKMyanJz8jDAejwcNDQ15WSzW0cBCqu
'@thumb+ DxeGXktby8PBOLfyHFSaanpwPXsbExak0wmUw+Pn7ExMREoPMgU1NTcIeQw+GgzgQee5PT6ZwDrRVwDi0tLUFEkYnQPQ8Fjx2pVCo0MjICmWVIE2w26xg8Hh8gvrLnoeh0OoRfRkitViO/3w/ZZYafObyMilYx61
'@thumb+ I3/7Sk7RCUiw1SfPWeh+L1epHFYkFutxsy4bQ9mUE5jaMor3n0O0dpa8nMbEqE0tGJ1Plm+f3Hj9QDMyjvxnNUcs+FeI2DN6F8ZKJ1Hgtfv82hspZhbOIF4jfbF7LqO46AzPrU1NRkx9t5EJ9vEXUZ9Q85it73hb
'@thumb+ deoeI744hQ9slAai1sNjvdbrf/hOfjwufzIZPR2IXLJhMN/W/Ot77GBpyIo3jcvqy2DhkZGbtNJpNxYWEBymwNUtxgMFhwyR1kXY6yzx00kCt/9IDMRQQfr/tbNUGKd3Z2kuLBX86Ec0rbu6ABQt6rhXxk2jGxmi
'@thumb+ DF9Xp9N3489LiFGeA09NdDPjqxTGIDcZKAgZK7Eyi/efTXmVrDcchvjs1MAvbcjJev96IJGBBo3uL3wNMxyMUGOYn5+XmQCwf2fL3OgyRwlTZP8e1xdFbeQ0AudrRa7ZpJwNg36jxIAvfawEeuavAlxFtHo9GsTG
'@thumb+ JxcTFa50ESOQ22D7ny3lKI48NoNHbMzs4is9lMHrVo4rT0U+JdOVd7rCxFzx5IxU0S/k9wAV93LoeRYRYq9rKkOjGE/540zsWU9AJZKoTbbLMKGu0v8O1HYhISBaUAAAAASUVORK5CYII=
