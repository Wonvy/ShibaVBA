'@id extend-upward
'@name Extend Upward
'@desc Select multiple shapes. In offset mode, [Click] Move downward by the specified offset. In extend mode, [Click] Stretch the top edge of each shape to the boundary of the last-selected reference shape.
'@author Xiaowan Briefing
'@icon data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAABAAAAAQCAYAAAAf8/9hAAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAACQSURBVDhPY7C2tvwv130WjkGAWD5IL9gAcsGoAUgG4AplQnywAY
'@icon+ MHAJ1DMkYB2BRAsTgWMTBGAdgUAHEaEH8H4gAkMThGAVgUZADxZyDuB+IvQOwIxChqUACaZDYQfwJiDyg/H8o3hvLBGAUgScAUuyGJgXA9EL8HYg2YGEwjOEGgYVcgRtYMwyDvIKmz/A8AwSXR2MCrpxQAAAAASU
'@icon+ VORK5CYII=

Option Explicit
Option Base 0

Private g_modeOffset As Boolean

Sub bt_StretchUp()
    On Error GoTo hexit
    Dim oShp As shape
    Dim i As Integer
    Dim oCount As Integer
    Dim oleft, oTop As Double
    Dim sWidth, sHeight As Double
    
    
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then Exit Sub
    If g_modeOffset Then
        'move_SelectShapes "bt_StretchUp"
        'Exit Sub
    End If
    
    oCount = ActiveWindow.Selection.ShapeRange.count
    
    If oCount > 1 Then
        Set oShp = ActiveWindow.Selection.ShapeRange(oCount)
        For i = 1 To oCount - 1
            
            With ActiveWindow.Selection.ShapeRange(i)
                oTop = .top
                If Round(.top, 0) = Round(oShp.top + oShp.height, 0) Then
                    .height = .height + oShp.height
                    .top = oShp.top
                Else
                    .height = .top + .height - oShp.top - oShp.height
                    .top = oShp.top + oShp.height
                End If
            End With
        Next
        
    Else
        
        With ActiveWindow.Selection.ShapeRange(1)
            .height = .top + .height
            .top = 0
        End With
        
    End If
hexit:
End Sub

