'@id swap-fill-and-line-color
'@name Swap Fill and Line Color
'@desc Select one or more shapes. [Click] Swap the shape fill color and text fill color of the selected shapes (supports gradients).
'@author Xiaowan Briefing
'@icon mso:ShapeFillColorPicker

Option Explicit
Option Base 0

Sub bt_SwapFillColors()
    On Error GoTo hexit
    ' 检查是否有选中的形状
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then
        MsgBox "Please select one or more shapes first.", vbExclamation
        Exit Sub
    End If
    
    Dim shp As shape
    Dim shapeFillColor As Long
    Dim textFillColor As Long
    Dim hasShapeFill As Boolean
    Dim hasTextFill As Boolean
    
    ' 遍历所有选中的形状
    For Each shp In ActiveWindow.Selection.ShapeRange
        ' 检查形状是否包含文本
        If shp.HasTextFrame And shp.TextFrame.HasText Then
            ' 检查形状是否有填充
            hasShapeFill = shp.Fill.Visible
            
            ' 检查文本是否有填充（修正访问方式）
            hasTextFill = (shp.TextFrame.TextRange.Font.Color <> 0)
            
            If hasShapeFill And hasTextFill Then
                ' 保存当前颜色
                shapeFillColor = shp.Fill.foreColor.RGB
                textFillColor = shp.TextFrame.TextRange.Font.Color
                
                ' 交换颜色
                shp.Fill.foreColor.RGB = textFillColor
                shp.TextFrame.TextRange.Font.Color = shapeFillColor
            Else
                ' 处理没有填充的情况（简便填充）
                If Not hasShapeFill And Not hasTextFill Then
                    ' 两者都没有填充，使用黑白默认互换
                    shp.Fill.Visible = msoTrue
                    shp.Fill.foreColor.RGB = RGB(255, 255, 255) ' 白色
                    shp.TextFrame.TextRange.Font.Color = RGB(0, 0, 0) ' 黑色
                ElseIf Not hasShapeFill Then
                    ' 形状没有填充，使用文本颜色填充形状，文本设为黑色
                    shp.Fill.Visible = msoTrue
                    shp.Fill.foreColor.RGB = shp.TextFrame.TextRange.Font.Color
                    shp.TextFrame.TextRange.Font.Color = RGB(0, 0, 0)
                Else ' 文本没有填充
                    ' 文本没有填充，使用形状颜色填充文本，形状设为白色
                    shp.TextFrame.TextRange.Font.Color = shp.Fill.foreColor.RGB
                    shp.Fill.foreColor.RGB = RGB(255, 255, 255)
                End If
            End If
        End If
    Next shp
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
