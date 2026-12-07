'@id snap-vertical-edge
'@name Snap Vertical Edge
'@desc Snap vertical edges. [Click] Remove vertical spacing in selection order and align to top. [Shift+Click] Remove vertical spacing in selection order while keeping top offset unchanged.
'@author Xiaowan Briefing
'@icon data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAB4AAAAeCAYAAAA7MK6iAAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAIJSURBVEhL7dcxSxxBGMZxhcRgIgTyBVSCKFYBU3icNmKhFrGITb
'@icon+ 5FtEyRTgsrbUVCPkkKLSNJb2Ep2hmCIYJ4ef7LO8s7e7s7ert2Ofgh8874PqzezcwNdbud3n3oNTS++6NoRN6FMWvuq2nwF+nJJ8a+cUoeXPWqCd4UQq/ljdVq0SMYNHhFbuVONqyWRI9gkOBpuRKetoin/y4f5a
'@icon+ W0GjwhVcHehSxIa8H4IDTnCWeshjFZk2/C/C95Ldk8PYImb66vQvOf8sxqwbAcCvNHVisPTikJ5ulOheb7VvNG5VyYn6fWVjDm5EyWXM3bEYL5GQf7QYo1K3pSUguWheBjxr5XNEixZg8xJQTzJ496RQNb3KYXQv
'@icon+ Bfxj4rGthiFsI3aCLv57OiQXFhS/4HZ6KBLbyxhbwxfIPGfFY0sAVs7gTzUYh+McX3SokG1oC9lWA+/FFj52lJLeqVEg2sQdjmtm1cxPbINvnW1TL0KNtuy5QFs6ETzG7DRh81lz1hngOCgyKfaxoM9laaHwhHnJ
'@icon+ /jCOQoZJ6jMZ/zwVWvVPCs/Baac6ivynMJ8xz+XAKY51KQ1enRNBiLcik0r8M1aFJaC8Yr+Swn8keqgrkAthpc5b1wteWKy1U3q9PjMYO5vIf/75bVMvQYKDjFAvi6QihfX/JQsCY0TulrXseFrAtf2HwtW1MW0q
'@icon+ /T+wcYIKOoRzT6fgAAAABJRU5ErkJggg==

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

Sub bt_AlignLineVertical()
    On Error GoTo hexit
    Dim oSld As slide
    Dim oShp As shape
    
    Dim i As Integer
    Dim oCount As Integer
    Dim oleft As Double
    Dim oTop As Double
    
    Dim oShift As Boolean
    Dim oCtrl As Boolean
    Dim oAlt As Boolean
    If isShiftPressed Then oShift = True
    If isCtrlPressed Then oCtrl = True
    If IsAltPressed Then oAlt = True
    
    
    Dim oRatio As Boolean
    If isShiftPressed Then: oRatio = True
    
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then Exit Sub
    oCount = ActiveWindow.Selection.ShapeRange.count
    
    Set oShp = ActiveWindow.Selection.ShapeRange(1)
    With oShp
        oleft = .left
        oTop = .top + .height
    End With
    For i = 2 To oCount
        With ActiveWindow.Selection.ShapeRange(i)
            '.TextFrame.TextRange.Text = i
            If oShift = False Then .left = oleft
            .top = oTop
            oTop = oTop + .height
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

