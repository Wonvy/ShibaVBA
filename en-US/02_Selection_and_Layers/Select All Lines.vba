'@id select-all-lines
'@name Select All Lines
'@desc Select all line shapes on the current slide.
'@author Xiaowan Briefing
'@icon mso:Arrow

Option Explicit
Option Base 0

Public Sub bt_AllLine()
    On Error GoTo hexit
    Dim oSld As Object
    Dim oShp As shape
    Set oSld = ActiveWindow.View.slide
    ActiveWindow.Selection.Unselect
    For Each oShp In oSld.Shapes
        With oShp
            If .Visible = msoTrue Then
                Select Case .Type
                    Case 9
                        .Select msoFalse
                    Case 1
                        If .AutoShapeType = -2 Then .Select msoFalse
                End Select
            End If
        End With
    Next
    Exit Sub
hexit:     WriteLog "bt_AllLine", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAFSSURBVFhH5ZZNToNQFIVx2B
'@thumb+ 0wcQ0mTB0wwYFaK8hPSUw6IfymCyBAYvxhNbUt1ZU4cD16bz1NugHubeKXvDw4b8DJPfe9h3EqnNGY/D0qYJrmJEmSt7Isp5Dkqapq1nXdikzcQJIny7IpmVjneX4NSR420batfiXYRFEUt5Dk4YYkE+tTMLFVNc
'@thumb+ FxNE3zzjMkedATuiYQx4biuIMkD0wMaZrqmUAcvDv0TdCJOYMkz2GL0nwPSZ5DT6hWAnFsadarBJugw2qjGgcqMZAJD5I86IkP6gkXkjyIY6BfPL1KHDWmbhz0e7ejE/MBkjx8XJOJz+NKOI5zadv2BV7HB3Hs6A
'@thumb+ LbV2I+n78EQbDcL0oBE3yLXsVx/ByGYYolOWhX2GRiVdf1t+/7C8jjw5lHUfRKpX+ij3/1ff/juu4jlseHG87zvCWXncaCP25Z1jmW/z2G8QuqMp8FbjySjAAAAABJRU5ErkJggg==
