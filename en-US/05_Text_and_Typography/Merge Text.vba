'@id merge-text
'@name Merge Text
'@desc Merge text from multiple selected shapes into a single text box.
'@author Xiaowan Briefing
'@icon mso:TextDialog

Option Explicit
Option Base 0

Sub bt_TextMerge()
    On Error GoTo hexit
    Dim oRng As ShapeRange
    Dim oFirstShape As shape
    Dim oSh As shape
    Dim x As Long
    Dim owidth As Long
    
    Set oRng = ActiveWindow.Selection.ShapeRange
    If oRng.count <= 1 Then Exit Sub
    
    Set oFirstShape = oRng(1)
    owidth = ArrGroupSize()(3)
    oFirstShape.width = owidth
    For x = 2 To oRng.count
        oFirstShape.TextFrame.TextRange.Text = _
            oFirstShape.TextFrame.TextRange.Text _
            & oRng(x).TextFrame.TextRange.Text
        
        If x < oRng.count Then
            oFirstShape.TextFrame.TextRange.Text = _
                oFirstShape.TextFrame.TextRange.Text
        End If
    Next
    
    For x = oRng.count To 2 Step -1
        oRng(x).Delete
    Next
    
    Set oRng = Nothing
    Set oFirstShape = Nothing
    Set oSh = Nothing
    Exit Sub
hexit:     WriteLog "bt_TextMerge", Err.Number, Err.Description
End Sub

Function ArrGroupSize()
    On Error GoTo hexit
    Dim oSld As slide
    Dim oShp As shape
    Dim oCount As Integer
    Dim x As Integer
    Dim L_left As Double
    Dim L_right As Double
    Dim L_top As Double
    Dim L_bottom As Double
    Dim pWidth As Double
    Dim pHeight As Double
    Dim oleft As Double
    Dim oTop As Double
    Dim owidth As Double
    Dim oheight As Double
    Dim Offset_x As Double
    Dim Offset_y As Double
    Dim oSize(5) As Double
    
    
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then
        ArrGroupSize = oSize()
        Exit Function
    End If
    
    ' 幻灯片大小
    With ActivePresentation.PageSetup
        pWidth = .slideWidth
        pHeight = .slideHeight
    End With
    
    Set oSld = ActiveWindow.Selection.SlideRange(1)
    oCount = ActiveWindow.Selection.ShapeRange.count
    
    ' 单个元素
    If oCount = 1 Then
        Exit Function
    End If
    
    With ActiveWindow.Selection.ShapeRange(1)
        L_left = .left
        L_right = .left + .width
        L_top = .top
        L_bottom = .top + .height
    End With
    
    For x = 2 To oCount
        With ActiveWindow.Selection.ShapeRange(x)
            If .left < L_left Then L_left = .left
            If .left + .width > L_right Then L_right = .left + .width
            If .top < L_top Then L_top = .top
            If .top + .height > L_bottom Then L_bottom = .top + .height
        End With
    Next
    
    '    Debug.Print "左: " & ConvertPointToCm(L_left) & " 厘米"
    '    Debug.Print "右: " & ConvertPointToCm(L_right) & " 厘米"
    '    Debug.Print "上: " & ConvertPointToCm(L_top) & " 厘米"
    '    Debug.Print "下: " & ConvertPointToCm(L_bottom) & " 厘米"
    
    ' 整体大小
    oleft = L_left
    oTop = L_top
    owidth = L_right - L_left
    oheight = L_bottom - L_top
    
    oSize(0) = 1
    oSize(1) = oleft
    oSize(2) = oTop
    oSize(3) = owidth
    oSize(4) = oheight
    
    ArrGroupSize = oSize()
    '    Debug.Print "整体-宽" & ConvertPointToCm(oWidth) & " 厘米"
    '    Debug.Print "整体-高" & ConvertPointToCm(oHeight) & " 厘米"
hexit:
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
