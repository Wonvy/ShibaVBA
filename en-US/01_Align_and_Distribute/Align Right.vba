'@id align-right
'@name Align Right
'@desc Select multiple shapes. [Click] Align right using the last-selected shape as the reference. [Ctrl+Click] Right-align text. [Shift+Click] Align all selected shapes as a whole to the right edge of the slide without grouping. [Ctrl+Shift+Click] Align to the right text boundary of the last-selected shape.
'@author Xiaowan Briefing
'@icon mso:ObjectsAlignRightSmart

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

Public Sub Run_bt_AlignRight()
    AdvancedAlign "bt_AlignRight"
End Sub

Public Sub AdvancedAlign(controlTag As String)
    On Error GoTo hexit
    Dim oSld As Object
    Dim oShp As shape
    Dim pWidth As Double, pHeight As Double, oLine As Double
    Dim x As Long, n As Long, oCount As Long
    Dim oShift As Boolean, oCtrl As Boolean, oAlt As Boolean
    If isShiftPressed Then oShift = True
    If isCtrlPressed Then oCtrl = True
    If IsAltPressed Then oAlt = True
    
    If ActiveWindow.Selection.Type < ppSelectionShapes Then Exit Sub
    Set oSld = ActiveWindow.View.slide
    pWidth = ActivePresentation.PageSetup.slideWidth
    pHeight = ActivePresentation.PageSetup.slideHeight
    oCount = ActiveWindow.Selection.ShapeRange.count
    
    Select Case controlTag
        Case "bt_AlignLeft": CustomAlign ("left") '左对齐
        Case "bt_AlignRight": CustomAlign ("right") '右对齐
        Case "bt_AlignTop": CustomAlign ("top") '顶对齐
        Case "bt_AlignBottom": CustomAlign ("bottom") '底对齐
        Case "bt_AlignCenterHorizontal"
            If oShift Then
                bt_AlignCenterHorizontal
                Exit Sub
            End If
            
            If oCount = 1 Then
                With ActiveWindow.Selection.ShapeRange(1)
                    .left = pWidth / 2 - .width / 2
                End With
            Else
                With ActiveWindow.Selection.ShapeRange(oCount)
                    oLine = .left + (.width / 2)
                End With
                For x = 1 To oCount - 1
                    Set oShp = ActiveWindow.Selection.ShapeRange(x)
                    With oShp
                        .left = oLine - (.width / 2)
                    End With
                Next
            End If
            
        Case "bt_AlignMiddleVertical"
            If oShift Then
                bt_AlignMiddleVertical
                Exit Sub
            End If
            If oCount = 1 Then
                With ActiveWindow.Selection.ShapeRange(1)
                    .top = pHeight / 2 - .height / 2
                End With
            Else
                With ActiveWindow.Selection.ShapeRange(oCount)
                    oLine = .top + (.height / 2)
                End With
                For x = 1 To oCount - 1
                    Set oShp = ActiveWindow.Selection.ShapeRange(x)
                    With oShp
                        .top = oLine - (.height / 2)
                    End With
                Next
            End If
    End Select
    Exit Sub
hexit:
    WriteLog "AdvancedAlign"
End Sub

Function CustomAlign(Optional ByVal oAlign As String = "left")
    Dim oSld As slide, oShp As shape
    Dim oShift As Boolean, oCtrl As Boolean, oAlt As Boolean
    Dim oShpR As ShapeRange
    Dim oShapeRange As ShapeRange
    Dim pWidth As Double, pHeight As Double
    
    If ActiveWindow.Selection.Type < ppSelectionShapes Then Exit Function
    If isShiftPressed Then oShift = True
    If isCtrlPressed Then oCtrl = True
    If IsAltPressed Then oAlt = True
    pWidth = ActivePresentation.PageSetup.slideWidth
    pHeight = ActivePresentation.PageSetup.slideHeight
    
    If ActiveWindow.Selection.HasChildShapeRange Then
        Set oShapeRange = ActiveWindow.Selection.ChildShapeRange '组内元素
    Else
        Set oShapeRange = ActiveWindow.Selection.ShapeRange '选中元素
    End If
    
    
    '选中多个对齐
    If oShapeRange.count > 1 Then
        If oShift And oCtrl Then '强制文本对齐
            CustomShapeAlign oShapeRange, oAlign, True
            Exit Function
        End If
    End If
    
    '组内文本对齐
    If oCtrl Then
        CustomTextAlign oShapeRange, oAlign
        Exit Function
    End If
    
    '组内整体对齐
    If oShift Then
        WholeAlign2 oShapeRange, oAlign
        Exit Function
    End If
    
    '选中单个对齐
    If oShapeRange.count = 1 Then
        Set oShpR = ActiveWindow.Selection.ShapeRange
        If ActiveWindow.Selection.HasChildShapeRange Then
            Select Case oAlign
                Case "left": oShapeRange(1).left = oShpR(1).left
                Case "right": oShapeRange(1).left = oShpR(1).left + oShpR(1).width - oShapeRange(1).width
                Case "top": oShapeRange(1).top = oShpR(1).top
                Case "bottom": oShapeRange(1).top = oShpR(1).top + oShpR(1).height - oShapeRange(1).height
            End Select
        Else
            Select Case oAlign
                Case "left": oShapeRange(1).left = 0
                Case "right": oShapeRange(1).left = pWidth - oShapeRange(1).width
                Case "top": oShapeRange(1).top = 0
                Case "bottom": oShapeRange(1).top = pHeight - oShapeRange(1).height
            End Select
        End If
        Exit Function
    End If
    
    '选中多个对齐
    If oShapeRange.count > 1 Then
        CustomShapeAlign oShapeRange, oAlign, False
        Exit Function
    End If
    
End Function

Sub bt_AlignCenterHorizontal()
    On Error GoTo hexit
    Dim oSld As Object
    Dim oShp As shape
    Dim oCount As Integer
    Dim x As Integer
    Dim L_left, L_right, L_top, L_bottom As Double
    Dim pWidth, pHeight, owidth, oheight As Double
    Dim Offset_x As Double
    Dim Offset_y As Double
    
    ' 幻灯片大小
    pWidth = ActivePresentation.PageSetup.slideWidth
    pHeight = ActivePresentation.PageSetup.slideHeight
    
    Set oSld = ActiveWindow.View.slide
    oCount = ActiveWindow.Selection.ShapeRange.count
    
    ' 单个元素
    If oCount = 1 Then
        With ActiveWindow.Selection.ShapeRange
            .Align msoAlignCenters, msoTrue
        End With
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
    
    ' 整体大小
    owidth = L_right - L_left
    oheight = L_bottom - L_top
    
    ' 偏移大小
    Offset_x = (pWidth - owidth) / 2 - L_left
    Offset_y = (pHeight - oheight) / 2 - L_top
    
    For x = 1 To oCount
        With ActiveWindow.Selection.ShapeRange(x)
            .left = .left + Offset_x
        End With
    Next
hexit:
End Sub

Public Sub bt_AlignMiddleVertical()
    On Error GoTo hexit
    Dim oSld As Object
    '    Set oSld = ActiveWindow.View.Slide
    Dim oShp As shape
    Dim oCount As Integer
    Dim x As Integer
    Dim L_left As Double
    Dim L_right As Double
    Dim L_top As Double
    Dim L_bottom As Double
    Dim pWidth As Double
    Dim pHeight As Double
    Dim owidth As Double
    Dim oheight As Double
    Dim Offset_x As Double
    Dim Offset_y As Double
    
    ' 幻灯片大小
    With ActivePresentation.PageSetup
        pWidth = .slideWidth
        pHeight = .slideHeight
    End With
    
    Set oSld = ActiveWindow.View.slide
    oCount = ActiveWindow.Selection.ShapeRange.count
    
    ' 单个元素
    If oCount = 1 Then
        With ActiveWindow.Selection.ShapeRange
            .Align msoAlignMiddles, msoTrue
        End With
        Exit Sub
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
    
    ' 整体大小
    owidth = L_right - L_left
    oheight = L_bottom - L_top
    
    ' 偏移大小
    Offset_x = (pWidth - owidth) / 2 - L_left
    Offset_y = (pHeight - oheight) / 2 - L_top
    
    For x = 1 To oCount
        With ActiveWindow.Selection.ShapeRange(x)
            .top = .top + Offset_y
        End With
    Next
hexit:
End Sub

Function CustomShapeAlign(ByVal oShapeRange As ShapeRange, ByVal oAlign As String, Optional oAlt As Boolean = False)
    Dim oShp As shape
    Dim i As Long, oCount As Long
    Dim oleft As Double, oTop As Double

    '参照物图形
    oCount = oShapeRange.count
    Set oShp = oShapeRange(oCount)
    Select Case oAlign
        Case "left": GoTo left
        Case "top": GoTo top
        Case "center": GoTo center
        Case "right": GoTo right
        Case "bottom": GoTo bottom
    End Select
 
left:
    With oShp
        If oAlt And .HasTextFrame Then
            If Len(.TextFrame.TextRange.Text) > 0 Then
                oleft = .TextFrame.TextRange.Lines(1).BoundLeft
            Else
                oleft = .left
            End If
        Else
            oleft = .left
        End If
        Debug.Print "oleft", oleft
    End With
    
    If oAlt Then
        For i = 1 To oCount - 1
            Set oShp = oShapeRange(i)
            If oShp.HasTextFrame Then
                If Len(oShp.TextFrame.TextRange.Text) > 0 Then
                    oShp.left = oleft - (oShp.TextFrame.TextRange.Lines(1).BoundLeft - oShp.left)
                Else
                    oShp.left = oleft
                End If
            End If
        Next
    Else
        For i = 1 To oCount - 1
            Set oShp = oShapeRange(i)
            oShp.left = oleft
        Next

    End If
    

    
    
    Exit Function
    
center:
    With oShp
        If oAlt And .HasTextFrame Then
            If Len(.TextFrame.TextRange.Text) > 0 Then
                oleft = .TextFrame.TextRange.Lines(1).BoundLeft
            Else
                oleft = .left
            End If
        Else
            oleft = .left
        End If
    End With
    For i = 1 To oCount - 1
        Set oShp = oShapeRange(i)
        If oAlt And oShp.HasTextFrame Then
            oShp.left = oleft - (oShp.TextFrame.TextRange.Lines(1).BoundLeft - oShp.left)
        Else
            oShp.left = oleft
        End If
    Next
    Exit Function
    
right:
    With oShp
        If oAlt And .HasTextFrame Then
            If Len(.TextFrame.TextRange.Text) > 0 Then
                oleft = .TextFrame.TextRange.Lines(1).BoundLeft + .TextFrame.TextRange.Lines(1).BoundWidth
            Else
                oleft = .left + .width
            End If
        Else
            oleft = .left + .width
        End If
    End With
    For i = 1 To oCount - 1
        Set oShp = oShapeRange(i)
        If oAlt And oShp.HasTextFrame Then
            If Len(oShp.TextFrame.TextRange.Text) > 0 Then
                oShp.left = oleft - _
                    (oShp.TextFrame.TextRange.Lines(1).BoundLeft + _
                    oShp.TextFrame.TextRange.Lines(1).BoundWidth - oShp.left)
            Else
                oShp.left = oleft - oShp.width
            End If
        Else
            oShp.left = oleft - oShp.width
        End If
    Next
    Exit Function
    
    
top:
    With oShp
        If oAlt And .HasTextFrame Then
            If Len(.TextFrame.TextRange.Text) > 0 Then
                oTop = .TextFrame.TextRange.Lines(1).BoundTop
            Else
                oTop = .top
            End If
        Else
            oTop = .top
        End If
    End With
    For i = 1 To oCount - 1
        Set oShp = oShapeRange(i)
        If oAlt And oShp.HasTextFrame Then
            If Len(oShp.TextFrame.TextRange.Text) > 0 Then
                oShp.top = oTop - (oShp.TextFrame.TextRange.Lines(1).BoundTop - oShp.top)
            Else
                oShp.top = oTop
            End If
        Else
            oShp.top = oTop
        End If
    Next
    Exit Function
    
    
bottom:
    With oShp
        If oAlt And .HasTextFrame Then
            If Len(.TextFrame.TextRange.Text) > 0 Then
                With .TextFrame.TextRange
                    oTop = .Lines(.Lines.count).BoundTop + .Lines(.Lines.count).BoundHeight
                End With
            Else
                oTop = .top + .height
            End If
        Else
            oTop = .top + .height
        End If
    End With
    For i = 1 To oCount - 1
        Set oShp = oShapeRange(i)
        If oAlt And oShp.HasTextFrame Then
            If Len(oShp.TextFrame.TextRange.Text) > 0 Then
                With oShp.TextFrame.TextRange
                    oShp.top = oTop - (.Lines(.Lines.count).BoundTop + .Lines(.Lines.count).BoundHeight - oShp.top)
                End With
            Else
                oShp.top = oTop - oShp.height
            End If
        
        Else
            oShp.top = oTop - oShp.height
        End If
    Next
    Exit Function
    
End Function

Function CustomTextAlign(ByVal oShapeRange As ShapeRange, ByVal oAlign As String)
    Dim oShp As shape
    Dim iAlign As Long
    
    Select Case oAlign
        Case "left": iAlign = 1
        Case "center": iAlign = 2
        Case "right": iAlign = 3
        Case Else: iAlign = 2
    End Select
    
    For Each oShp In oShapeRange
        If oShp.HasTextFrame Then
            oShp.TextFrame.TextRange.ParagraphFormat.Alignment = iAlign
        End If
    Next
End Function

Function WholeAlign2(ByVal oShapeRange As ShapeRange, ByVal oText As String)
    On Error GoTo hexit
    Dim oSld As Object, oShp As shape
    Dim oCount As Long, x As Long, selCount As Long
    Dim L_left#, L_right#, L_top#, L_bottom#
    Dim pWidth#, pHeight#, owidth#, oheight#
    Dim Offset_x#, Offset_y#
    
    '幻灯片大小
    pWidth = ActivePresentation.PageSetup.slideWidth
    pHeight = ActivePresentation.PageSetup.slideHeight
    
    Set oSld = ActiveWindow.View.slide
    selCount = ActiveWindow.Selection.ShapeRange.count
    oCount = oShapeRange.count
    
    '单个元素
    If oCount = 1 Then
        oShapeRange.Align msoAlignCenters, msoTrue
    End If
    
    With oShapeRange(1)
        L_left = .left
        L_right = .left + .width
        L_top = .top
        L_bottom = .top + .height
    End With
    
    For x = 2 To oCount
        With oShapeRange(x)
            If .left < L_left Then L_left = .left
            If .left + .width > L_right Then L_right = .left + .width
            If .top < L_top Then L_top = .top
            If .top + .height > L_bottom Then L_bottom = .top + .height
        End With
    Next
    
    ' 整体大小
    owidth = L_right - L_left
    oheight = L_bottom - L_top
    
    Select Case oText
        
        Case "left"
            Offset_x = L_left
            For x = 1 To oCount
                With oShapeRange(x)
                    .left = .left - Offset_x
                End With
            Next
            
        Case "right"
            Offset_x = pWidth - owidth - L_left
            For x = 1 To oCount
                With oShapeRange(x)
                    .left = .left + Offset_x
                End With
            Next
            
        Case "top"
            Offset_y = L_top
            For x = 1 To oCount
                With oShapeRange(x)
                    .top = .top - Offset_y
                End With
            Next
            
        Case "bottom"
            Offset_y = pHeight - oheight - L_top
            For x = 1 To oCount
                With oShapeRange(x)
                    .top = .top + Offset_y
                End With
            Next
            
    End Select
    Exit Function
hexit:
End Function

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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAPSSURBVFhHYxgyQE5OTjwxMX
'@thumb+ FWQUHB8tzc3CXEYKDapZmZmcusrKxcgSBJU1NTEGoc6YCLi0t96tSpfz5//vz/w4cP/9+/f08Qg9Tu27fvv52dXWFISMhCW1tbGahxZAHVBQsWvPtPIjh69Oh/a2vrbKADZjg5OUlBzSILqM6dO5dkBxw6dIh6Dp
'@thumb+ g3b97AhQArK6v69OnTf//48eP/169f/3/58oUgBqk9ePDgf3t7+4LQ0NDplIYAFzAXTCsrK1tSUlKykBgMVLsoLy8PlPi8wsPD5xLlAA8PD3Og4hqgi8uBuAwZe3p6Fjo4OBQ6OzsThYEWFgHNKzAxMbGMiIhYQJ
'@thumb+ QDgJbXgoLt9u3b/2/cuIGCr1+/ThK+c+fO/w0bNvwHWpwP9ABxUQDy6b1796BJiHJw/Phx0hIhyAEg31ILkJwNRx0wKBxw8+ZNqHbKweHDh0lzQFhYWMX9+/eh2ikHJ06c+G9jY5NLtAOACouARe6P5cuXf126dO
'@thumb+ kXQnjF8mXvVq1c8QqGly9b9h4ut2LF176+vi+Ojo4ZQI/NJMoBenp6orKyssZ8fHz6hLCQkJCxlKphoKSiTpSIrFqosKxaGD8/vx0XK4MmVI2BvLy8HrAhohwZGbmEKAeQCiwzZuS6Vq69516z4bl71fonLlUbZs
'@thumb+ t5TxOASoOBgoICH7CEXUETB+hYRwq4V65u9mvZ/Suo++h//9Z9/z1rN63RDy+XhyphUFNTEwLWBctp4gAYcCtbmeHTuOOpX8seoCP2Ah2xcYNheIkSSA7UFqTIAUKyhhISWnYaknrOqtiwqKqJorCCsZpH1foen8
'@thumb+ ad3/1a4Y7YYhbTrMDHwMBLkQMsEztmedVt/uhesfIdNuxWvvKdR+WaV96N2975NG7/69u0479f8y5wdHjUbd6qaeNnFhEeSlx1jA3YZ09fEzH10v9gYBzjwqD4D2jb9x9kOQyDQsEXGCV6Xpk5kWGBxJUD2IBlYu
'@thumb+ c8r4YtP4CJ7QtWXLHqi0f12o9A33/yRQ4BoIM86zZvVrP0MaEoBCQMHOUUrfyM5a389bFhaSNPHSkDNz2Pmo093o3bfwBzBCQ31G3abh7fL8/PwMBD81zgUroyxqdh+32w5UCfe4Esj2xSAclRnAvwAX41Sx7Xsh
'@thumb+ UVQIu/BHUf+R/QfgBk+U7T2DZVqBIGVVVVYaADVgN7SNJQIeoACQlDTuuU/jJgGfDWo2rtTyD+5laxertxdI0aVAkYgEIgKChoAbCPKAkVohIwNGTR8srUUHWKMwWlBVmLQENhORNxqCwyYAKWhvKGQPVQ/mABDA
'@thumb+ wAC3lowgneQAgAAAAASUVORK5CYII=
