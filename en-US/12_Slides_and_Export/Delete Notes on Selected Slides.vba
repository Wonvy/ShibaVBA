'@id delete-selected-slides-notes
'@name Delete Notes on Selected Slides
'@desc Deletes speaker notes on the selected slides, or across all slides when triggered with Shift.
'@author Xiaowan Briefing
'@icon mso:GroupWorkflowVisualDesignerManage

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

Sub bt_DeleteNote()
    On Error GoTo hexit
    Dim oSld As slide, oSldR As SlideRange
    Dim i As Integer
    Dim counter As Integer
    Dim title As String
    title = "Delete Notes on Selected Slides"
    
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
        With oSld.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange
            If .Text <> "" Then
                counter = counter + 1
            End If
        End With
    Next
    
    If counter = 0 Then
        MsgBox "No notes found; nothing to delete.", , title
        Exit Sub
    End If
    
    If MsgBox("You selected " & oSldR.count & " slide(s) with [" & counter & "] slide note(s). Delete them?", vbYesNo) = vbYes Then
        For Each oSld In oSldR
            With oSld.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange
                If .Text <> "" Then
                    oSld.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text = ""
                End If
            End With
        Next
    End If
    Exit Sub
hexit:     WriteLog "bt_DeleteNote", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAGqSURBVFhH7ZfPSwJREMf97/
'@thumb+ oTOnbqUuAlKAh1MyultsigNUvoUgqFpQhBBaVWlvaDpMzskh51V1GvBdPMc+sQCDZvL8EOfI7fed+dN/PePocdvyOzPT5WO3VHS4nJHSupnrhiR9rosLlM/yglpxJQC8FnUbUUqIagEHMGzWX6B7klQSM7C43MDN
'@thumb+ TTbsTDxC1yUK6PRxUKUaffXKZ//BhAoXG9DK2HLSn03JLI9WcD9YwCzdt16LzsQ7u0xwO1Rn4VDSiMCogtUKB+7pKCvwVprMCdBt1KEjrlAxakNfJBmQp4hVh8BQvUZjEHrwkVMApr0H6OQftplwdqjZsVYYZh4H
'@thumb+ sKIsgmkwh/CsQWXMyDfhVA/EwCmGNOpglD0H1LQec1waJbSUETt5FyMSrg651mZ9NS9BrRx6wAHUQ0UnigsCjHZQ4iL+iXC6KJ9NwiG+oj5hjSFKjQug8jG0zCPROcKbDvAvsuILF9F/z/uwC1EncBNSH9FdPfLY
'@thumb+ 4jCw/m4DYhGbCQwQ0c4sOkqgmBlcC7NtjD5BifT8X4hEpurYRyJoMjQ+YydpjhcHwBaypS9Sh/aoEAAAAASUVORK5CYII=
