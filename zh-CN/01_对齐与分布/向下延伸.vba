'@id extend-downward
'@name 向下延伸
'@desc 选择多个图形 偏移模式下【单击】 向上移动指定的偏移的大小 延伸模式下【单击】 最后选择的图形为参考对象，拉伸图形下边到参考图形边界
'@author 小顽简报
'@icon data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAABAAAAAQCAYAAAAf8/9hAAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAACZSURBVDhPY7C2tvyPBZsBMUgOHdcBMYpaBhgAcmC4HojfA7EFkh
'@icon+ gI5wHxJyA2homhAJggFNcC8QcgtoTyY4H4CxA7QvlgjAKQJaC4GohBhtQAMUhzABCjqEEB6JJQXA7Ev4A4HkkMjlEANgVQrIZFDIxRADYFhPAgAUCn/JfrPgvHIEAsH6QXbAC5YNQAJANwhTIhvrW15X8AsBzR8Q
'@icon+ PIZ4EAAAAASUVORK5CYII=

Option Explicit
Option Base 0

Private g_modeOffset As Boolean

Sub bt_StretchDown()
    On Error GoTo hexit
    Dim oSld As slide
    Dim oShp As shape
    
    Dim i As Integer
    Dim oCount As Integer
    Dim oleft, oTop As Double
    Dim sWidth, sHeight As Double
    
    
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then Exit Sub
    If g_modeOffset Then
        'move_SelectShapes "bt_StretchDown"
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
                If Round(.top + .height, 0) = Round(oShp.top, 0) Then
                    .height = oShp.top + oShp.height - .top
                Else
                    .height = oShp.top - .top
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
            .height = sHeight - .top
        End With
    End If
hexit:
End Sub

