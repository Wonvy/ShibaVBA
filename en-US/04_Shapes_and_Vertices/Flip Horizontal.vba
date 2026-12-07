'@id flip-horizontal
'@name Flip Horizontal
'@desc Flip horizontally or mirror 3D rotation. [Click] Default horizontal flip. [Shift+Click] 3D rotation mirror. (AlignDistributeHorizontally2: [Click] Default horizontal distribution. [Ctrl+Click] Zero spacing. [Shift+Click] Distribute using the first gap.)
'@author Xiaowan Briefing
'@icon mso:ObjectFlipHorizontal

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

Public Sub ObjectFlipHorizontal2()
    On Error GoTo hexit
    If isShiftPressed Then
        bt_ShapeThreeD_Mirror '三维镜像
    Else
        Application.CommandBars.ExecuteMso "ObjectFlipHorizontal"
    End If
    Exit Sub
hexit:
End Sub

Sub bt_ShapeThreeD_Mirror()
    On Error GoTo hexit
    Dim oSld As slide, oShp As shape
    If ActiveWindow.Selection.Type < ppSelectionShapes Then Exit Sub
    Set oSld = ActiveWindow.Selection.SlideRange(1)

    For Each oShp In ActiveWindow.Selection.ShapeRange
        With oShp.ThreeD
            If .Visible Then
                .RotationX = 360 - .RotationX
                .RotationZ = 360 - .RotationZ
            End If
        End With
    Next
    Exit Sub
hexit:     WriteLog "bt_ShapeThreeD_Mirror", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAALNSURBVFhHYxgFo2CoAhYgZo
'@thumb+ QwwQDEpw+Ii4tTSk1NnWdlZaUHFWKor69vnjJlSgaUS1tQV1dXVV5e/svOzs4EKsQAtHzT1q1b73R0dMhChWgDkpOTdYG+vQt0wF9gCOhDhRmmTZu2/PLly/9XrVpVBxWiCWAFWtzX3t7+H0h/Q3bAjBkzlv748e
'@thumb+ P/iRMnrpaWlhpChakLgL63r62tfQl1wBdkB0ydOnXJv3///r948eL/ihUrJgGFWCEy1ANcJSUlK1paWv63trbidAAInDx58kleXp4LVIo6ID8/PwKY+D41Nzf/BzkCmwP+/PkDdsCrV6/+AxPkCmBu4YdKUwbc3d
'@thumb+ 0lgJbvBfm8oaGBoANA4NKlS29mzZoVAZWmDJSVleUDLf7V1NREtAM+fvz4d9euXXuB5YUEVAl5IDw8XAOY8C6CLAVZTqwDQODWrVtv58yZUwhVQhZgBvq+DRTvjY2NJDvg58+f/w8ePHg8IyNDG6qMNBATE2NZU1
'@thumb+ PzBNn3pDgABB48ePBt/vz5LUAlpNUVtra27NXV1YvQfU+qA0CF06lTp65NnDjRDqqUOADMx0FAy96BHIBsOakOAIHnz59/27Rp00wPDw9eqHL8wMfHRxiY8LaBLEL3PTkO+Pv37/8LFy7cB1ZYflDl+EFRUVEG0K
'@thumb+ LvsGyHjkl1AAi8e/fu67Zt29YFBweLQLVgB76+vspA35+GFTrYMDkOAIGbN2/eBYZCGlQLVsAKrMmA0d78H4RBIYANt7W1gRyAUhsCq+OlUHtwgu/fv/85dOjQ9uLiYk2oNlQgKyurAJR8jM/3IAwKAaC6PxYWFv
'@thumb+ Bqd8KECSuBWe7/3bt3/9+5cwcDg8Rv3Ljxf//+/T+BnqiCakMFioqKvMAoCA0JCYkKCAiIwIWDgoIiQerk5OQEoFrBZUZWVlZMenp6BC4MlI8AOjwhOjqaNu2FUTAKhihgYAAAnSgloa9ct/gAAAAASUVORK5CYI
'@thumb+ I=
