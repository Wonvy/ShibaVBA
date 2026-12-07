'@id select-same-color
'@name Select Same Color
'@desc Select all shapes on the current slide that share the same color as the selected shape.
'@author Xiaowan Briefing
'@icon mso:SmartArtGraphicsShapesGiveFeedback

Option Explicit
Option Base 0

Public Sub bt_SameColor()
    On Error GoTo hexit
    Dim oSld As slide
    Dim oShp As shape
    
    Dim oColor As Long
    
    Dim sWidth As Long
    Dim sHeight As Long
    
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then Exit Sub
    If ActiveWindow.Selection.ShapeRange.count > 1 Then Exit Sub
    
    Set oSld = ActiveWindow.View.slide
    
    With ActiveWindow.Selection.ShapeRange(1)
        If .Fill.Visible = msoTrue Then
            oColor = .Fill.foreColor.RGB
        Else
            Exit Sub
        End If
    End With
    
    ActiveWindow.Selection.Unselect
    For Each oShp In oSld.Shapes
        With oShp
            If .Fill.Visible = msoTrue And .Visible = msoTrue Then
                If .Fill.foreColor.RGB = oColor Then
                    .Select msoFalse
                End If
            End If
        End With
    Next
    Exit Sub
hexit:     WriteLog "bt_SameColor", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAOISURBVFhH1ZVpTJJxHMetrd
'@thumb+ 62+UJfZ62ttTXdrFTQSkUBD1BASTNrCIgHeIUlV5maszLT8iCOPEC8rzzyWId2Z1vHWqlhWUau8i2s1v79H32qqeB4nifX/G6fl/y+H35/9sNlXWd/IsedmcP3YKYfcYqITN42b0aQK/pxYkmpKhZIG6ss2XUVtq
'@thumb+ zacqszZNdX2I4bK83CywWR6Bh8CefFumXVVcwre+rAyRY15KqTqMHpfiOQaC8+g2M2Lk7DkWixcDsU+I4MhVvAhLxDB8TaC2Y4ZvPiNBxhpvM94Op/yNp14ESz2iG5pmq7AhJt6SQcg1/ARaLaIqy7MiNu0cylNF
'@thumb+ avQGSsnks11cxlN6l/5rVqgNRYSUygK2JP6ADHN7ePtU+K0Mn2lWnigvWaBMo1TfxKrsZTahv5EZVFRTlysaFyYkECr8BNLplr5oeAuVQasKTQwCcEERXMJAU55APEIqCAd2zvW6oy1Rlpm/anFH0OzAL34vwNX9
'@thumb+ Po4DUvGBMTScHg/bGDoCyVq0tvrLHlNuEUGDvkb/gMv7W9ktV4AzEnHgDnhFENaSa1lYhAA16Bt4hAMquekMATro/RKobvLgiyjxC+tTDk3wjspKW4e8We8fBi5vyhKJKa1xBLbdexQpuXo2FTTcPxFO3EEf+nyy
'@thumb+ UwC1ByDILw/AELXXndRld0WX8TrOr/QlYOzgao7HBqZJZcOPbgqKhQbD4W8Gpa8FcCk8CucLEbXdEzzzp/FzAKhzHBKn0IyKqhkfHDJMMnUaizAtOw9q+AZ7R8e5ii+zsyMCJ/ABPM4tuAJOsdH2STmi12BEpEHK
'@thumb+ OkVQsUXfqF8oJBE8jQld6HtRsW22G8YmUeYcpuK14Bsqz38UjMSgEzvAPneYwavr78ZYa+bDLzWtlUVu2lUV6Jwg+tXsxaCXxMpoIu5r54WLEJgqx85S8fyVoK9LN8uWiN46yVwCwU6IvyiUNrHGetBJAL2hvtcw
'@thumb+ itcRyiAiRZ3yMo0GfLDF8oRfiWHgZeHA382BrtvRWtcRyiAkHy7ufaEM+EOzF+JTfYfmeHOKTiYY5fvils7260YvUQEYiCAjRZ2xQ6Cl8IC+S1Of/vZi//XQA5xXRlzw+8AtS89qW3HWt2MFJd6cruWU7po4WBWI
'@thumb+ i5NA6osvaltx1PAiV6BtzCE5q8YwpZqVPIO6eg+Cg5rWrpbSeY3zfbWdZzXFx+AVUuumTrOF9+AAAAAElFTkSuQmCC
