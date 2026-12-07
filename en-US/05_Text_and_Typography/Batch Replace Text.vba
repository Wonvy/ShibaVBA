'@id batch-replace-text
'@name Batch Replace Text
'@desc Replace text in selection order. [Click] First select the target text boxes to update in order, then select the source text boxes in matching order to replace their text.
'@author Xiaowan Briefing
'@icon mso:TextDialog

Option Explicit
Option Base 0

Public Sub bt_ReplaceText()
    On Error GoTo hexit
    Dim oShp1 As shape, oShp2 As shape
    Dim oText1 As String, oText2 As String
    Dim oCount As Long
    Dim i As Long
    Dim onum As Long
    Dim oShpR As ShapeRange

    If ActiveWindow.Selection.Type = ppSelectionNone Then Exit Sub
    Set oShpR = ActiveWindow.Selection.ShapeRange
    oCount = oShpR.count
    
    If oCount < 2 Then
        MsgBox "Please select two text layers"
        Exit Sub
    End If

     '组 vs 组
    If oShpR(1).Type = msoGroup And oShpR(2).Type = msoGroup Then
        GoTo groupAndgroup
        Exit Sub
    End If
    
     '组 vs 形
    If oShpR(1).Type = msoGroup Then
        GoTo groupAndShape
        Exit Sub
    End If
    
    '形 vs 形
    '选择多个图形
    If IsEven(oCount) = False Then
        MsgBox "You selected " & oCount & " shape(s) (an odd count). Please check your selection."
        Exit Sub
    End If
    GoTo ShapeAndShape
    
    Exit Sub
    
ShapeAndShape:


    onum = ActiveWindow.Selection.ShapeRange.count / 2
    
    For i = 1 To onum Step 1
        oText1 = ActiveWindow.Selection.ShapeRange(onum + i).TextFrame.TextRange.Text
        ActiveWindow.Selection.ShapeRange(i).TextFrame.TextRange.Text = oText1
    Next i
    Exit Sub

   
    'get group has textnumber
    
groupAndShape:
    Exit Sub
    
groupAndgroup:
    Exit Sub
hexit:      WriteLog "bt_ReplaceText", Err.Number, Err.Description
End Sub

Function IsEven(i As Long) As Boolean
    IsEven = ((i And 1) = 0)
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAALESURBVFhH7VZJa1NhFI0FrY
'@thumb+ YiqZvQEG0oGkUiIYuQgWSRAUMGyDzPc36BiFaEbgQRXSiKP0FcuRFdKEVUBLUWXFgURESoonShoRYjPM99vQHBtGLzXkHIgct7ufcbzj33ft+LYoQR/meMw/awjZFj2+ByuZzRaPReIpFYJAuFQqfgJkLbg0gkcr
'@thumb+ 7ZbAqtVkvodDpCLpdbMplMMxyWF3a7fapYLD6s1WpCqVQSqtUqPXupVCrHQ+SFx+NJYcNv5XJ5Dc8l2BqRQSluILxrfZR82JlOp6+Q/Nh4GUrMwRYbjYaQz+ffud3uYzxOHqD5jhYKhVdEAHV/FovFDoDIZSJQqV
'@thumb+ R+JJPJEzxUHiDLKjYS6w7JL5APJLIgsUokoMYdm802IQ6WAROQ/yZv1AUBLznRlDP4/ZRUwXPZ5/MdF0dLDZx1Ezb4SAQg/wO9Xj/FIUU2m71KjUiG2Dl2SwtkfJLkr9fr1HCzcO1Yj4jkYijDCqmAHnlkNBqnOS
'@thumb+ QNdDrdXsg/zzJ/CofDDg6JMBgMqkwm85jL8z0YDCY4JA0CgYAP5/4z3XzY4LZKpdoP9+7fDVfzpb5CVBL4pLuaUVdxcb71vuC4vUD3L8D6zwVI/x4kxT7A+xv4DvP04WCxWKaR9RPKjEiQzO12+w8jPxGkMSDyEy
'@thumb+ QbvMRwwIcnj6y7RADPt/F4fA5H7bTf75/tG/1Gmc4g8/tEglRAT9zSarVDl2Eci16n7GhRbH6N/QOB2seQfY/GguwHkDdzaGvAJWPEkXtNBLDgVyyY5NBAoFwHMf45l6uHxjzLoa0BGXVIUiKAhV/Sp5hDG2EMil
'@thumb+ 0kAjQH7/MgNcmxf4NSqdyHy+cuLUYk0NUk/1//eiHrOE7NKs0D6a7X691UtQ2hVquVVqs15HQ6cw6HI2M2mw9xaFNoNJpJfJCCmJOnufindIRDI4wwwgAoFL8AR21Anko1gOoAAAAASUVORK5CYII=
