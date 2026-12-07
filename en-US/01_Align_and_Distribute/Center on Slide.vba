'@id center-on-slide
'@name Center on Slide
'@desc Select multiple shapes. [Click] Center selected shapes on the slide. [Ctrl+Click] Center-align text. [Shift+Click] Align all selected shapes as a whole to the slide center without grouping.
'@author Xiaowan Briefing
'@icon mso:ZoomFitToWindow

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

Sub bt_AlignCenter()
    On Error GoTo hexit
    Dim oSld As Object, oShp As shape
    Dim oCtrl As Boolean, oShift As Boolean
    Dim pWidth As Double, pHeight As Double

    If isCtrlPressed Then oCtrl = True
    If isShiftPressed Then oShift = True


    'If ActiveWindow.Selection.Type < ppSelectionShapes Then Exit Sub
    
    pWidth = ActivePresentation.PageSetup.slideWidth
    pHeight = ActivePresentation.PageSetup.slideHeight
    
    Set oSld = ActiveWindow.View.slide
    
    If oCtrl Then
        For Each oShp In ActiveWindow.Selection.ShapeRange
            With oShp
                If .HasTextFrame Then
                    .TextFrame.TextRange.ParagraphFormat.Alignment = ppAlignCenter
                End If
            End With
        Next
        Exit Sub
        
    Else
        If oShift Then
            bt_AlignCenterHorizontal
            bt_AlignMiddleVertical
        Else
            For Each oShp In ActiveWindow.Selection.ShapeRange
                With oShp
                    .left = pWidth / 2 - .width / 2
                    .top = pHeight / 2 - .height / 2
                End With
            Next
            Exit Sub
        End If
    End If
    Exit Sub

hexit:
End Sub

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

Private Function isShiftPressed() As Boolean
    isShiftPressed = ((GetKeyState(VK_SHIFT) And &H8000) <> 0)
End Function

Private Function isCtrlPressed() As Boolean
    isCtrlPressed = ((GetKeyState(VK_CONTROL) And &H8000) <> 0)
End Function

Private Function IsAltPressed() As Boolean
    IsAltPressed = ((GetKeyState(VK_MENU) And &H8000) <> 0)
End Function

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAANeSURBVFhH7ZZNaBNBFMcLgt
'@thumb+ 6l3nqK914selLw3IugZw8iCh5ERdSCh2hJq6BgpSSG0goqVFvapCr00x6KNWnSbL6zm2xTa/NJC5F8mO/kOW+66SZx22wahB76gz/ZnZmd95+3b2bTdsShobOz85RCoTjd3t6ukKuOjg4qqT4p4ViM0dXVdVIIK6
'@thumb+ LRaN663e6szWbLyBXrdhA5Mw67XbJfSk6nM6tSqXqFsCJ6vX4UmmTZ+xvGDUHhTj5arfa5EFZkYmLig9DfkGKpDB+X1uBizxc4d08HfWMMxP/khN7GqNXqfiGsSDMG5mwRuPb6O9xU/4Bbbwxw9dUSDM37oCj0N0
'@thumb+ K2gVgsBhzHAc/zu/L5fGB1eMDl5sDDeqncLAcMaWM5b81YfDaRSAizicg2QIqGThIKhSAYDFKFiCLhEEQj4X9UM45cMwwDpOiE2URkGyC7AjKZjHDXPFtbW3SOepoyUElhNpulqwqHw3uq0l8oFOgzeN2SAZdLNF
'@thumb+ Aul6mJXC4H+Xx+X+FYBA3gHPU0NBBP52CGCVH3qWSStqXTaUiSazSEK41EInuqkoEoubZYHTDNhOnWrdDQgOoTA4/ercKaj9s1UCqVoFgsUkmtulqVDESjEVKELrpdh+c42oZIGtBPTlIDI/Neerj0jtlrDGAGcP
'@thumb+ XxeFx+BogBfAW3h1bgwsPP8NW8SdslDUzpdww8GbXAmTuToBqvNXDQDKCBu8MmOEsWpZ1habtGs88rSKTzcGNwCXrqXkErGbg+uAyP35ugUNwx1rAG/JE4jCzwwHo8LWcAi1A764NYMkvbkIYGkDxxi+6x8pGDZA
'@thumb+ C3oYMUYaFqByCyDCDVBxGuHCfGFeLpuJ+qzwFPqychHj4HZXt7u7WTED9GVqu15guH2lj3w+bGOhH+7ujXTz+s1Y0zGAytGUilUhAIBHa/cKgA0YrdC0abF1ZdPKw6eTA5fLDMcLC+sVnzNcRffCX1yDawF7PWMF
'@thumb+ zu/waX+hbgyrNF6H46B5oZjhSbMKABLRtAFmxB6FZOw/kHUzA0y5I9LjM6QdKATqcbE/plw0azsOiJCXfyIf/AXwhhRQYGBl5aLBY/KRxejoxENouJtzNmfsVolBxTLyMZZzab/Uql8r4QtoZjRCeIjv9nYQyMdc
'@thumb+ RhoK3tL3Bjo9YtP6d3AAAAAElFTkSuQmCC
