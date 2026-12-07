'@id delete-selected-slides-animations
'@name Delete Animations on Selected Slides
'@desc Deletes all animations on the selected slides, or across all slides when triggered with Shift.
'@author Xiaowan Briefing
'@icon mso:AnimationPreviewMenu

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

Sub bt_DeleteAnimation()
    On Error GoTo hexit
    Dim oSld As slide, oSldR As SlideRange
    Dim i As Integer
    Dim counter As Integer
    Dim title As String
    title = "Delete Animations on Selected Slides"
    
    If isShiftPressed Then
        Set oSldR = ActivePresentation.Slides
    Else
        If ActiveWindow.Selection.Type = ppSelectionNone Then
            MsgBox "Please select the slides to delete first, then click again." & Chr(10) & "(To delete on all slides, hold [Shift] and click again.)", , title
            Exit Sub
        End If
        Set oSldR = ActiveWindow.Selection.SlideRange
    End If
    
    For Each oSld In oSldR
        For i = oSld.TimeLine.MainSequence.count To 1 Step -1
            counter = counter + 1
        Next i
    Next oSld
    
    If counter = 0 Then
        MsgBox "No animations found; nothing to delete.", , title
        Exit Sub
    End If
    
    If MsgBox("You selected " & oSldR.count & " slide(s) with [" & counter & "] animation(s). Delete them?", vbYesNo) = vbYes Then
        For Each oSld In oSldR
            'Loop through each animation on slide
            For i = oSld.TimeLine.MainSequence.count To 1 Step -1
                'Remove Each Animation
                oSld.TimeLine.MainSequence.item(i).Delete
                'Maintain Deletion Stat
            Next i
        Next oSld
    End If
    Exit Sub
hexit:     WriteLog "bt_DeleteAnimation", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAATCSURBVFhH7ZZ/TFtVFMfrNC
'@thumb+ b+Y+Ki0yUbib/3nxnqn4VsrW2hLaWwueg0uk1NlilDK0hfgZaug1YGJcNtiVNGKXWUAi22UMqPrQM2KDD52UqUDNwC22BTnNHNoDme+7hAhZYxHP3LT/JN++6975zz7j3nvMf5n/9CzP5jW/gpps30MvLEMY4Tok
'@thumb+ wHQy8jy1aJ+hGxpu6qONvZTocii0Bp5csNrSDNabi97eBXL9DhyBGf5SxOOnIBklFCpiqDDkeGre/rHxVrXJcT885C0uetIFY7O+hUZBCkWWRyvRekhzyQoGvE36YZQbrlVTq99oiyakuT8s+DVNvAihxDnMpuoN
'@thumb+ Nry0vJyscx+ycTc8/MByDXnwOsBj+Hy32QLls7RIxtD5v9Ws98AAl4FLLcFuClmhJwyTqqe0AuXydIs+6Jy7RbhUz1KcFnFRZsMDax1l0r0dS7US1iTX0bPvkFaY57MkHXPO98TrLDzSDJcV/Htd24zidW153He7
'@thumb+ z4v0mSU18v1rhr47JqHSJltXu7omwX9bwAL6PqaYmmzrWruB92GrshKb8dM5yoDeQGolZWxJFU614SABmTHW5hj0NuIJpdT+4ner3oIuwo7IL4bNdxXkbNeup2KRhhKj7hbeJ0qZPViU3YQ43X0HYydbM8PIU5Fs
'@thumb+ 94mGQ3KbVQRlciUqLJRzowRxrbYvaf3ELNr4ztKUUb8PyqSPThtz28SJOS5XkhTuMu5HCAWl0FQpVDJdU1zbBll3P3INhkzPUCP8sz8vK7RQfQxGOoJ1APEXurQpheIcBuN05KLZTTOcnwqV/LbphKzvzGbap01Q
'@thumb+ wP9Z4N+P3TQ0NDv/b09FysqanR83i856nZeyM+2/l9Imm/IRwTkS3nqVxjTKG56sroD6MQBr/fP2U0Gt+mZlcGP80SI8Pax2QK6ZxsOz+rYZIpKKu89fP134ijgSuXwObzwszff7GOg5mYmICCgoI3qPm7I1TZ1U
'@thumb+ n5WBGLHJMsJxLrzoCcMbvGx0Z+oj6gcyQAe7/Uw/EmO0zdmqajCwwODk4JBIJN1MWyPEC+euT42g12Pvc2lGFybmOcN0ornXZqm6X70jB8ZCqCD1Hq6hIYxB1ZjNls1lIf4Yn94OiL2GLvJLClSPr+bG2j8xEh44
'@thumb+ jnK207Yz+2VPT29vZRuyxzAaSfPgGp5qPwSXkxeAa66OwsXQh1Ex6B0vYeacnEOUlCub4VJBp3GTfV/BRdwtm48ZlN/kCAPfs5ggMg+tRyDA6cKoSvvXXwx5932DVYHTepifDg9leQjkgk0TZcEzL2d+hUMBtIqb
'@thumb+ FWKYsDUJAASo1QEhTAwMDADXp/aF55K3c9bv/NHcYufNN5vo1JKXmOTi3mYazz71irlOAADuIRKCxfQNNgN52dxefzLf8pJ1Jad0t1zTMilV1Bh8Jis9kM1C4LCYAkIHlqnaMMAuNjdGYBk8mUSW8PjSCt4k2e4n
'@thumb+ QsvVwWqVT6bCAQ+IXaho4f/bDvpAFKztXB9O//Sg+Wvr6+cS6XO59H9wVsLrtJkyEMX70Mnn4f+38xo6OjMzqdjnw93X9IENhkZqMIQX9//1heXl4iXb42REdHb7ZarWpMsk5SaqTrdXZ2tpeXl6uioqKepMsQDu
'@thumb+ cfR6qwSNZt5tcAAAAASUVORK5CYII=
