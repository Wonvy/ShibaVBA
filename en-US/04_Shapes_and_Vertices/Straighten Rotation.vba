'@id straighten-rotation
'@name Straighten Rotation
'@desc Rotate selected shapes or lines to align straight horizontally or vertically.
'@author Xiaowan Briefing
'@icon mso:SyncThisfolderMarkedSplit

Option Explicit
Option Base 0

Sub bt_LineVertical()
    On Error GoTo hexit
    Dim oSld As slide
    Dim oShp As shape
    Dim leftA As Double
    Dim topA As Double
    Dim leftB As Double
    Dim topB As Double
    Dim oLine As Double
    
    If ActiveWindow.Selection.Type = ppSelectionNone Then Exit Sub
    If ActiveWindow.Selection.ShapeRange.count < 1 Then Exit Sub
    Set oSld = ActiveWindow.Selection.SlideRange(1)
    
    For Each oShp In ActiveWindow.Selection.ShapeRange
        oShp.Rotation = 0
        If oShp.Type = 9 Or oShp.AutoShapeType = -2 Then
            With oShp
                oLine = dist(.left, .top + .height, .left + .width, .top)
                
                If .width > .height Then
                    leftA = .left
                    topA = .top
                    leftB = leftA + oLine
                    topB = topA
                Else
                    leftA = .left
                    topA = .top
                    leftB = leftA
                    topB = topA + oLine
                End If
                .PickUp '复制样式
                .Delete
            End With
            
            With oSld.Shapes.AddLine(leftA, topA, leftB, topB)
                .Apply
                .line.Visible = msoTrue
                .line.backColor.RGB = RGB(255, 0, 0)
            End With
        Else
            If oShp.Type = 1 Then oShp.Rotation = 0
        End If
    Next
    Exit Sub
hexit:     WriteLog "bt_LineVertical", Err.Number, Err.Description
End Sub

Function dist(x1, y1, x2, y2)
    dist = Sqr((x2 - x1) ^ 2 + (y2 - y1) ^ 2)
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAL6SURBVFhH7ZRdSFNRHMANpZ
'@thumb+ CgiIryRYwI6tGgoOIWPrSSlptoMcR8sUnubm7eO+e9182lQTo3N3Vf9+7bza3N+a2B77300LsVPdRLRC8RoUUip3PuTvaFxWp39LAfHO655/8//D/Pv6xEiSJQrrLoz+J98dGGHKx5IbKpDzsnqq9U78bHxeG201
'@thumb+ rXmxE+mecjoH8pDuiEe6XNZd2PxdJyw6g5YpzyvLAsREFPygcdmAQ9Sd+rO3brYawiLfqIa9a6HAemB37AzYRAb5pf1wmjF7FYWjr9wz2WxUlkFMASADPMglawk1gsLRp+iIBGP7IzQTF6lAV9xBnEYmlphfWlE5
'@thumb+ 5n39cd/j++1Ny8F6vkTzPXfQZv/wgVG8tYVxLAlPKDvrkIysCbdtfgSSzOD6KN2EMlJnx9c+HNTveQBR/vSFfYaUC1RnVnswHATAe2ugKjSizOj9ra2gpDzJW9+zABIwkDbjYENP7hHZuoY+zeBVOG32Bz3S6mnu
'@thumb+ TtA1icPwRBlOtDzjhyIPeMgjAiYUsj2FuxyjZNOt0hY9K7ZlmMianvh03XPTm+AEW7chp/iVwtr6Sm3KvbbxlmoXda2CBDjutYRcQQG0991UFOwGHzFA0hLP43OgTrQRjdk/5lOMVgV6PGgil+rwvnBgop2LqQUZ
'@thumb+ R20cE0/6FTGD4nXi4ULUPMMWPS91yMDjqBGo2e8rw0RJ1aY8r7Dr13Bg0bOO9J3qbG1wpLyyB92pT2v0VGkBNsNihGjAx/GzYuH1aXBn3EIWMygXVkGBlFaUdfVB466X0kV6srsap0aAMjt9AbRxkQy4EykvS+bv
'@thumb+ fcP45VpIf02kzm+ag4H5hs8DMZsF3DouJBJdxjA6spoOVHzPioMNA03cQwjECS5Al8tCO6qKMFbwsHy7Jr8XgcUBTF1dTU7FMoFDcbGxubGhoaflgKuVxxlai7DPfKn2W/W0qlUlVfX38em/sVmIE2juPS8HsK/l
'@thumb+ bAS1XQgaOFWiqVqkomkx3IWStR4r+grOwLFn+6Bo1c1yoAAAAASUVORK5CYII=
