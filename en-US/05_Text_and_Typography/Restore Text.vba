'@id restore-text
'@name Restore Text
'@desc Select multiple shapes. [Click] Restore text into a combined text box. [Shift+Click] Restore text and delete the original shapes.
'@author Xiaowan Briefing
'@icon mso:TextDialog

Option Explicit
Option Base 0

#If VBA7 Then
    Private Declare PtrSafe Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
#Else
    Private Declare Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
#End If

Private Const VK_SHIFT As Long = &H10
Private Const VK_CONTROL As Long = &H11
Private Const VK_MENU As Long = &H12

Public Sub bt_ShapeEdit()
    On Error GoTo hexit
    Dim oSld As slide
    Dim oShpR As ShapeRange, oShp As shape, bShp As shape, shp As shape
    Dim oFontSizeZoom As Double
    Dim x As Long, i As Long
    Dim cName As String
    Dim oShift As Boolean, oCtrl As Boolean, oAlt As Boolean
    Dim tLeft As Double, tTop As Double, tWidth As Double, tHeight As Double
    If isShiftPressed Then oShift = True
    If isCtrlPressed Then oCtrl = True
    If IsAltPressed Then oAlt = True
    
    Set oSld = ActiveWindow.Selection.SlideRange(1)
    
    If ActiveWindow.Selection.Type < ppSelectionShapes Then Exit Sub
    Set oShpR = ActiveWindow.Selection.ShapeRange
    ActiveWindow.Selection.Unselect
    For i = oShpR.count To 1 Step -1
        With oShpR(i)
            If .Tags("hasText") = "1" Then
            
                oFontSizeZoom = val(oShpR(i).width) / val(oShpR(i).Tags("offsetWidth"))
                Debug.Print "oFontSizeZoom: " & oFontSizeZoom
                tLeft = .left - val(.Tags("offsetLeft"))
                tTop = .top - val(.Tags("offsetTop")) * oFontSizeZoom
                tWidth = val(.Tags("width"))
                tHeight = val(.Tags("height"))
                
                Set shp = oSld.Shapes.AddTextbox(msoTextOrientationHorizontal, tLeft, tTop, tWidth, tHeight)
                
                    shp.TextFrame.WordWrap = .Tags("WordWrap") '自动换行
                    shp.TextFrame2.TextRange.Font.spacing = val(.Tags("FontSpacing")) '字间距
                    shp.TextFrame.TextRange.ParagraphFormat.SpaceWithin = val(.Tags("SpaceWithin")) '行间距
                    shp.TextFrame.TextRange.ParagraphFormat.SpaceBefore = val(.Tags("SpaceBefore"))   '段前距
                    shp.TextFrame.TextRange.ParagraphFormat.SpaceAfter = val(.Tags("SpaceAfter")) '段后距
                    shp.TextFrame.AutoSize = .Tags("AutoSize") '自动大小
                    shp.TextFrame.TextRange.ParagraphFormat.Alignment = .Tags("Alignment") '对齐方式
                    
                    shp.TextFrame.MarginTop = val(.Tags("MarginTop")) '上边距
                    shp.TextFrame.MarginBottom = val(.Tags("MarginBottom")) '下边距
                    shp.TextFrame.MarginLeft = val(.Tags("MarginLeft")) '左边距
                    shp.TextFrame.MarginRight = val(.Tags("MarginRight")) '右边距
                    
                    shp.TextFrame.TextRange = .Tags("Text") '文本
                    shp.TextFrame.TextRange.Font.size = val(.Tags("FontSize")) * oFontSizeZoom '字号
                    'shp.TextFrame.TextRange.Font.Color = Val(.Tags("FontColor")) '颜色
                    shp.TextFrame.TextRange.Font.Color = RGB(0, 0, 0)
                    shp.TextFrame.TextRange.Font.Bold = val(.Tags("FontBold")) '加粗
                    shp.TextFrame.TextRange.Font.Italic = val(.Tags("FontItalic")) '倾斜
                    
                    shp.TextFrame.TextRange.Font.name = .Tags("FontName")
                    shp.TextFrame.TextRange.Font.NameAscii = .Tags("NameAscii")
                    shp.TextFrame.TextRange.Font.NameComplexScript = .Tags("NameComplexScript")
                    shp.TextFrame.TextRange.Font.NameFarEast = .Tags("NameFarEast")
                    shp.TextFrame.TextRange.Font.NameOther = .Tags("NameOther")
                    shp.TextFrame.TextRange.Font.NameAscii = .Tags("FontNameAscii")
                    shp.TextFrame.TextRange.ParagraphFormat.Alignment = .Tags("TextAlignment")
                    shp.width = val(.Tags("width"))
                    shp.height = val(.Tags("height"))
                    shp.Select msoFalse
                    If oShift Then .Delete
            End If
        End With
    Next
    
    Exit Sub
hexit:     WriteLog "bt_ShapeEdit", Err.Number, Err.Description
End Sub

Private Function isShiftPressed() As Boolean
    isShiftPressed = ((GetKeyState(VK_SHIFT) And &H8000) <> 0)
End Function

Private Function isCtrlPressed() As Boolean
    isCtrlPressed = ((GetKeyState(VK_CONTROL) And &H8000) <> 0)
End Function

Private Function IsAltPressed() As Boolean
    IsAltPressed = ((GetKeyState(VK_MENU) And &H8000) <> 0)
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
