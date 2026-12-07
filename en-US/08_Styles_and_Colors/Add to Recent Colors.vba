'@id add-to-recent-colors
'@name Add to Recent Colors
'@desc Add the color of the selected shape to the recently used colors list.
'@author Xiaowan Briefing
'@icon mso:ShadingColorPicker

Option Explicit
Option Base 0

Sub bt_ColorAdd()
    On Error GoTo hexit
    Dim oShp As shape
    Dim oGdiStop As GradientStop
    If ActiveWindow.Selection.Type = ppSelectionNone Then Exit Sub
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then Exit Sub
    For Each oShp In ActiveWindow.Selection.ShapeRange
        If F_HasGradient(oShp) Then
            For Each oGdiStop In oShp.Fill.GradientStops
                ActivePresentation.ExtraColors.add oGdiStop.Color.RGB
            Next
        Else
            ActivePresentation.ExtraColors.add oShp.Fill.foreColor.RGB
        End If
    Next
    Exit Sub
hexit: WriteLog "bt_ColorAdd", Err.Number, Err.Description
End Sub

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

Private Sub WriteLog(ByVal errName As String, Optional ByVal ErrNumber As Long = 0, Optional ByVal ErrDescription As String = "")
    If ErrNumber = 0 And Err.Number <> 0 Then
        ErrNumber = Err.Number
        If ErrDescription = "" Then ErrDescription = Err.Description
    End If
    If ErrNumber <> 0 Then
        Debug.Print "[ShibaVBA] " & errName & " (" & ErrNumber & "): " & ErrDescription
    End If
End Sub

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAM2SURBVFhH7ZdrSFNhGMdnXi
'@thumb+ AoiIjID/mhQlbfVjOopTLMszbnJYXpHEpDptORVMSYayJGGXYZuM3EXbC5pCVOLdQZswvhdB8ixUaD9c2+dTUNR9Z4e898JpuXzTlOEPiDcc7z7D3P//88L+8Zo/1XiMXifZWVlfkCgaC0oqKiQCKRHICvqKe6uv
'@thumb+ pgbW3t5bq6upMymSwVf05IpdIrOD4MS6gFGxBhA3QIA/D5/P14KiIIqaWoqEjEYDCSIAyAxVlVVVXXIaQWgiCEaWlpKRDSRCJRtsvl+mG1Wj9hY2GToQQulyuk0+nJ5L1QKMyanJz8jDAejwcNDQ15WSzW0cBCqu
'@thumb+ DxeGXktby8PBOLfyHFSaanpwPXsbExak0wmUw+Pn7ExMREoPMgU1NTcIeQw+GgzgQee5PT6ZwDrRVwDi0tLUFEkYnQPQ8Fjx2pVCo0MjICmWVIE2w26xg8Hh8gvrLnoeh0OoRfRkitViO/3w/ZZYafObyMilYx61
'@thumb+ I3/7Sk7RCUiw1SfPWeh+L1epHFYkFutxsy4bQ9mUE5jaMor3n0O0dpa8nMbEqE0tGJ1Plm+f3Hj9QDMyjvxnNUcs+FeI2DN6F8ZKJ1Hgtfv82hspZhbOIF4jfbF7LqO46AzPrU1NRkx9t5EJ9vEXUZ9Q85it73hb
'@thumb+ deoeI744hQ9slAai1sNjvdbrf/hOfjwufzIZPR2IXLJhMN/W/Ot77GBpyIo3jcvqy2DhkZGbtNJpNxYWEBymwNUtxgMFhwyR1kXY6yzx00kCt/9IDMRQQfr/tbNUGKd3Z2kuLBX86Ec0rbu6ABQt6rhXxk2jGxmi
'@thumb+ DF9Xp9N3489LiFGeA09NdDPjqxTGIDcZKAgZK7Eyi/efTXmVrDcchvjs1MAvbcjJev96IJGBBo3uL3wNMxyMUGOYn5+XmQCwf2fL3OgyRwlTZP8e1xdFbeQ0AudrRa7ZpJwNg36jxIAvfawEeuavAlxFtHo9GsTG
'@thumb+ JxcTFa50ESOQ22D7ny3lKI48NoNHbMzs4is9lMHrVo4rT0U+JdOVd7rCxFzx5IxU0S/k9wAV93LoeRYRYq9rKkOjGE/540zsWU9AJZKoTbbLMKGu0v8O1HYhISBaUAAAAASUVORK5CYII=
