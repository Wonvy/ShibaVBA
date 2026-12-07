'@id extend-rightward
'@name Extend Rightward
'@desc Select multiple shapes. In offset mode, [Click] Move rightward by the specified offset. In extend mode, [Click] Stretch the right edge of each shape to the boundary of the last-selected reference shape.
'@author Xiaowan Briefing
'@icon data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAABAAAAAQCAYAAAAf8/9hAAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAACuSURBVDhPrZIxCsJAFERzEk8g6UPE2iJdakvBA1ik0gPkbJ7FEE
'@icon+ uLdQb+hIX9YTfog0fYzfxhs6Rq2yZUGZhZUy/5TBS78Rk8uM/gXwrqeFAKy7swOMIXPGhQitwJ6ABn2Nl6cwG9wDc8a0+UFtA7/MA918LyLvHwEU7woT1RcoIT5B3cbL2poIf89qsGpcgV8D9YLi5WWN5FBckwFS
'@icon+ UnSIapyBZYbpWfC5jxbcIX8N3SBSD/IGwAAAAASUVORK5CYII=

Option Explicit
Option Base 0

Private g_modeOffset As Boolean

Sub bt_StretchRight()
    On Error GoTo hexit
    Dim oSld As slide
    Dim oShp As shape
    Dim i As Integer
    Dim oCount As Integer
    Dim oleft, oTop, oRight, oBottom As Double
    Dim sWidth, sHeight As Double
    
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then Exit Sub
    If g_modeOffset Then
        'move_SelectShapes "bt_StretchRight"
        'Exit Sub
    End If
    oCount = ActiveWindow.Selection.ShapeRange.count
    
    If oCount > 1 Then
        Set oShp = ActiveWindow.Selection.ShapeRange(oCount)
        With oShp
            oleft = .left + .width
            oTop = .top + .height
        End With
        
        For i = 1 To oCount - 1
            
            With ActiveWindow.Selection.ShapeRange(i)
                If Round(.left + .width, 0) = Round(oShp.left, 0) Then
                    .width = oShp.left - .left + oShp.width
                Else
                    .width = oShp.left - .left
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
            .width = sWidth - .left
        End With
    End If
hexit:
End Sub

