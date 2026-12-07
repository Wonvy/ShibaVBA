'@id extend-leftward
'@name Extend Leftward
'@desc Select multiple shapes. In offset mode, [Click] Move leftward by the specified offset. In extend mode, [Click] Stretch the left edge of each shape to the boundary of the last-selected reference shape.
'@author Xiaowan Briefing
'@icon data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAABAAAAAQCAYAAAAf8/9hAAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAACPSURBVDhPY7C2tvyPCzMQAGA1ct1n/2MDIHGoOpyAaAOACnFhKh
'@icon+ gAVY8VQPVj0wjCcUBMtgtSgfgzEAeRY0AeEH8CYm8Qn1QDyoD4AxA7w8RICQNDIP4LxAVQPsQAEl1QDsQfgdgNJkZOGOQAMSgA/UB8cmMhCYhBhkRSkg4igHgwJGUQgQtD9eME1taW/wH86NIGaBVcsAAAAABJRU
'@icon+ 5ErkJggg==

Option Explicit
Option Base 0

Private g_modeOffset As Boolean

Sub bt_StretchLeft()
    On Error GoTo hexit
    Dim oSld As slide
    Dim oShp As shape
    Dim i As Integer
    Dim oCount As Integer
    Dim oleft, oTop As Double
    Dim sWidth, sHeight As Double
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then Exit Sub
    If g_modeOffset Then
        'move_SelectShapes "bt_StretchLeft"
        'Exit Sub
    End If
    oCount = ActiveWindow.Selection.ShapeRange.count
    
    If oCount > 1 Then
        Set oShp = ActiveWindow.Selection.ShapeRange(oCount)
        With oShp
            oleft = .left + .width
            oTop = .top + .height
        End With
        Debug.Print oShp.left + oShp.width
        
        For i = 1 To oCount - 1
            
            With ActiveWindow.Selection.ShapeRange(i)
                If Round(.left, 0) = Round(oShp.left + oShp.width, 0) Then
                    .left = .left - oShp.width
                    .width = .width + oShp.width
                Else
                    .width = .left - oleft + .width
                    .left = oleft
                End If
            End With
        Next
        
    Else
        
        ' 幻灯片尺寸
        With ActivePresentation.PageSetup
            sWidth = .slideWidth
            sHeight = .slideHeight
        End With
        
        With ActiveWindow.Selection.ShapeRange(1)
            .width = .left + .width
            .left = 0
        End With
        
    End If
    
hexit:
End Sub

