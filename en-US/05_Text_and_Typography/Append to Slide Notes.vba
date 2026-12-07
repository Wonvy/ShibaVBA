'@id append-to-slide-notes
'@name Append to Slide Notes
'@desc Select multiple text boxes or text ranges. [Click] Append the selected text to the end of the slide notes.
'@author Xiaowan Briefing
'@icon mso:GroupWorkflowVisualDesignerManage

Option Explicit
Option Base 0

Public Sub bt_TextAddNote()
    On Error GoTo hexit
    Dim surl As String
    With ActiveWindow.Selection.SlideRange(1).NotesPage.Shapes.Placeholders(2).TextFrame.TextRange
        .Text = .Text & ActiveWindow.Selection.TextRange.Lines.words
    End With
    Exit Sub
hexit:     WriteLog "bt_TextAddNote", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAGqSURBVFhH7ZfPSwJREMf97/
'@thumb+ oTOnbqUuAlKAh1MyultsigNUvoUgqFpQhBBaVWlvaDpMzskh51V1GvBdPMc+sQCDZvL8EOfI7fed+dN/PePocdvyOzPT5WO3VHS4nJHSupnrhiR9rosLlM/yglpxJQC8FnUbUUqIagEHMGzWX6B7klQSM7C43MDN
'@thumb+ TTbsTDxC1yUK6PRxUKUaffXKZ//BhAoXG9DK2HLSn03JLI9WcD9YwCzdt16LzsQ7u0xwO1Rn4VDSiMCogtUKB+7pKCvwVprMCdBt1KEjrlAxakNfJBmQp4hVh8BQvUZjEHrwkVMApr0H6OQftplwdqjZsVYYZh4H
'@thumb+ sKIsgmkwh/CsQWXMyDfhVA/EwCmGNOpglD0H1LQec1waJbSUETt5FyMSrg651mZ9NS9BrRx6wAHUQ0UnigsCjHZQ4iL+iXC6KJ9NwiG+oj5hjSFKjQug8jG0zCPROcKbDvAvsuILF9F/z/uwC1EncBNSH9FdPfLY
'@thumb+ 4jCw/m4DYhGbCQwQ0c4sOkqgmBlcC7NtjD5BifT8X4hEpurYRyJoMjQ+YydpjhcHwBaypS9Sh/aoEAAAAASUVORK5CYII=
