'@id delete-selected-slides-hidden-layers
'@name Delete Hidden Layers
'@desc Deletes hidden shapes on the selected slides, or across all slides when triggered with Shift.
'@author Xiaowan Briefing
'@icon mso:SlideHide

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

Sub bt_DeleteShapeHide()
    On Error GoTo hexit
    Dim oSld As slide, oSldR As SlideRange
    Dim i As Integer
    Dim counter As Integer
    Dim title As String
    title = "Delete Hidden Layers"
    
    If isShiftPressed Then
        Set oSldR = ActivePresentation.Slides
    Else
        If ActiveWindow.Selection.Type = ppSelectionNone Then
            MsgBox "Please select the slides to delete first," & Chr(10) & "(To delete on all slides, hold [Shift] and click again.)", , title
            Exit Sub
        End If
        Set oSldR = ActiveWindow.Selection.SlideRange
    End If
    
    For Each oSld In oSldR
        For i = oSld.Shapes.count To 1 Step -1
            With oSld.Shapes(i)
                If .Visible = msoFalse Then
                    counter = counter + 1
                End If
            End With
        Next i
    Next oSld
    
    If counter = 0 Then
        MsgBox "No hidden layers found; nothing to delete.", , title
        Exit Sub
    End If
    
    If MsgBox("You selected " & oSldR.count & " slide(s) with [" & counter & "] hidden layer(s). Delete them?", vbYesNo) = vbYes Then
        For Each oSld In oSldR
            For i = oSld.Shapes.count To 1 Step -1
                With oSld.Shapes(i)
                    If .Visible = msoFalse Then
                        .Delete
                    End If
                End With
            Next i
        Next oSld
    End If
    Exit Sub
hexit:     WriteLog "bt_DeleteShapeHide", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAANkSURBVFhH7ZffS5NRGMeluu
'@thumb+ y2f6CbysugmyRC8MIZBGJ1kST0wwvvyhQmOC3TmYIYYRorbFKSLdeymZomOM1pG07z55yT5XSbS6Wpm/vpvr3n7KwpLV+17So/cHjfPe8zns/OOe85ZwkHHBAmPT39WGlpaZpcLk8TCoWC5uZmQUVFhaCmpkbQ2N
'@thumb+ goKCwsFCgUCnptaGgQ1NXVCcRiMc3bbX5VVRWJnc/JybmUm5t7gpUOIZVKa5xOJwirq6sIBoNwuVzweDwIBAJYW1ujz8jV7/fD6/WC5JO83eSTmMPhgE6ng0gkkmRnZx9hpUNMTU010W/ECbfbjaGhIdjtdkgkkj
'@thumb+ JWNkJvb+8rlhtzSFGlUgmz2Uw/19bWlrOyEQYHB+MiMDMzA61WC4PBQIeKEFVgbGwspgKbm5sYHh6mY07mh81mw8rKCn0WVaCzszNmAhsbGxgYGMD09DSLAPPz8zsLcMkxEXCtO6D9qobFYmGRELwCseiBRZsFlR
'@thumb+ IZBsZMLBKBV2B0dPSfBPT6KeQ9lOJcngxXyj/BaHWwJyF4BbiZui8BfxDQdHWi7eZFZN6uQ0pxO5JyZbj3cpBOvjC8AiqVas8Ca04vens+QifOwverp3E9/xkVSClQ4GpFB36ue1hmHCah1baIbmU9zN35cOuK8P
'@thumb+ zJY6QJ5UgVfaACmZUdcDj3INDe3r5rAYPRhC/dCiz13YVdXYQHT18gubCNK67EBVELznJDUPZag8gA7EJgcnKSVyC8uAyPfMOm3w3LxHvcKK3HmTst9FenFLzjxv8tMrnun7OHNqMwvAJ8ewHZ6dRqNV1Sw6x7gm
'@thumb+ joNuDWo8+4XNZGC4ubtDD/2F6cwCuw016wtLSEvr4+WK1WFtmO1xeAbcWJVZeXRf6EV+Bve4HJZEJ/f//vjWS/8ApEWwnHx8eh0Wjg8/lYZP8sLCxgeXmZ3kcV2PoaktMOKUwEYgE5JU1MTNB5RIgq0NXV9YY8JF
'@thumb+ 3d09MDlUqFubk5zM7Owmg07ruR84Ber6eHkjCcQCUrG4Gb3SXEkLxmZDuNJ9XV1fdZ2RDFxcWHuVNriUwmC4yMjAS44Qhw60LMG9cTgdbWVm1WVtZxVjoEd0w+ybVrGRkZiampqaeSkpLi0RKTk5MTuXJHQ1W3wP
'@thumb+ 0nOMRuD/jfSEj4Be0UPUDvzS3BAAAAAElFTkSuQmCC
