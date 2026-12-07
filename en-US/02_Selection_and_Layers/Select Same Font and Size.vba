'@id select-same-font-and-size
'@name Select Same Font and Size
'@desc Select all shapes on the current slide that use the same font family and font size as the selected shape.
'@author Xiaowan Briefing
'@icon mso:TextDialog

Option Explicit
Option Base 0

Public Sub bt_SameFont()
    On Error GoTo hexit
    Dim oSld As Object
    Dim oShp As shape
    Dim oSize As Long
    
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then Exit Sub
    If ActiveWindow.Selection.ShapeRange.count > 1 Then Exit Sub
    
    Set oSld = ActiveWindow.View.slide
    
    If ActiveWindow.Selection.ShapeRange(1).HasTextFrame Then
        
        With ActiveWindow.Selection.TextRange
            oSize = .Font.size
        End With
        
        ActiveWindow.Selection.Unselect
        For Each oShp In oSld.Shapes
            With oShp
                If .HasTextFrame And .Visible = msoTrue Then
                    If .TextFrame.TextRange.Length > 0 Then
                        If .TextFrame.TextRange.Font.size = oSize Then
                            .Select msoFalse
                        End If
                    End If
                End If
            End With
        Next
    End If
    Exit Sub
hexit:     WriteLog "bt_SameFont", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAALESURBVFhH7VZJa1NhFI0FrY
'@thumb+ YiqZvQEG0oGkUiIYuQgWSRAUMGyDzPc36BiFaEbgQRXSiKP0FcuRFdKEVUBLUWXFgURESoonShoRYjPM99vQHBtGLzXkHIgct7ufcbzj33ft+LYoQR/meMw/awjZFj2+ByuZzRaPReIpFYJAuFQqfgJkLbg0gkcr
'@thumb+ 7ZbAqtVkvodDpCLpdbMplMMxyWF3a7fapYLD6s1WpCqVQSqtUqPXupVCrHQ+SFx+NJYcNv5XJ5Dc8l2BqRQSluILxrfZR82JlOp6+Q/Nh4GUrMwRYbjYaQz+ffud3uYzxOHqD5jhYKhVdEAHV/FovFDoDIZSJQqV
'@thumb+ R+JJPJEzxUHiDLKjYS6w7JL5APJLIgsUokoMYdm802IQ6WAROQ/yZv1AUBLznRlDP4/ZRUwXPZ5/MdF0dLDZx1Ezb4SAQg/wO9Xj/FIUU2m71KjUiG2Dl2SwtkfJLkr9fr1HCzcO1Yj4jkYijDCqmAHnlkNBqnOS
'@thumb+ QNdDrdXsg/zzJ/CofDDg6JMBgMqkwm85jL8z0YDCY4JA0CgYAP5/4z3XzY4LZKpdoP9+7fDVfzpb5CVBL4pLuaUVdxcb71vuC4vUD3L8D6zwVI/x4kxT7A+xv4DvP04WCxWKaR9RPKjEiQzO12+w8jPxGkMSDyEy
'@thumb+ QbvMRwwIcnj6y7RADPt/F4fA5H7bTf75/tG/1Gmc4g8/tEglRAT9zSarVDl2Eci16n7GhRbH6N/QOB2seQfY/GguwHkDdzaGvAJWPEkXtNBLDgVyyY5NBAoFwHMf45l6uHxjzLoa0BGXVIUiKAhV/Sp5hDG2EMil
'@thumb+ 0kAjQH7/MgNcmxf4NSqdyHy+cuLUYk0NUk/1//eiHrOE7NKs0D6a7X691UtQ2hVquVVqs15HQ6cw6HI2M2mw9xaFNoNJpJfJCCmJOnufindIRDI4wwwgAoFL8AR21Anko1gOoAAAAASUVORK5CYII=
