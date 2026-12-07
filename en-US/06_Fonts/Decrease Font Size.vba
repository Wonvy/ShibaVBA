'@id decrease-font-size
'@name Decrease Font Size
'@desc Decrease font size (ideal for titles). [Click] Decrease by 1. [Shift+Click] Decrease by 10. [Ctrl+Click] Decrease by 0.1.
'@author Xiaowan Briefing
'@icon mso:FontSizeDecrease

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

Public Sub bt_FontSizeDecrease()
    Dim oUnit As Double
    If isShiftPressed Then
        oUnit = -10
    Else
        If isCtrlPressed Then
            oUnit = -0.1
        Else
            oUnit = -1
        End If
    End If
    SetFontSize oUnit
End Sub

Public Sub SetFontSize(ByVal oUnit As Double)
    On Error GoTo hexit
    Dim oShp As shape, bShp As shape
    Dim i As shape
    Dim tt As TextRange
    
    If ActiveWindow.Selection.Type = ppSelectionNone Then Exit Sub
    
    'Select Text
    If ActiveWindow.Selection.Type = ppSelectionText Then
        For Each tt In ActiveWindow.Selection.TextRange.Characters
            tt.Font.size = tt.Font.size + oUnit
        Next
        Exit Sub
    End If
    
    'ChildShape
    With ActiveWindow.Selection
        If .HasChildShapeRange Then
            For Each oShp In .ChildShapeRange
                Change_FontSize oShp, oUnit
            Next
            Exit Sub
        End If
    End With
    
    'Shape and ShapeGroup
    For Each oShp In ActiveWindow.Selection.ShapeRange
        With oShp
            If .Type = msoGroup Then
                For Each bShp In oShp.GroupItems
                    Change_FontSize bShp, oUnit
                Next
            Else
                Change_FontSize oShp, oUnit
            End If
        End With
    Next
    
    Exit Sub
hexit:         WriteLog "SetFontSize", Err.Number, Err.Description
End Sub

Function Change_FontSize(oShp As shape, oUnit As Double)
    Dim i As Integer, j As Integer
    Dim tt As TextRange
    With oShp
        'table
        If .Type = msoTable Then
            With .Table
                For i = 1 To .Rows.count Step 1
                    For j = 1 To .Columns.count Step 1
                        If .cell(i, j).Selected Then  '= True bug
                            For Each tt In .cell(i, j).shape.TextFrame.TextRange.Characters
                                tt.Font.size = tt.Font.size + oUnit
                            Next
                        End If
                    Next j
                Next i
            End With
            Exit Function
        End If
        
        'other shape
        If .TextFrame.HasText Then
            For Each tt In .TextFrame.TextRange.Characters
                tt.Font.size = tt.Font.size + oUnit
            Next
        End If
        
    End With
    
    Exit Function
hexit:     WriteLog "Change_FontName_new", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAJ5SURBVFhHYxgWwDy+Xd4yvk
'@thumb+ ddO6BEyRAJg/hWSZ1qVnFdSlCltAG2GZODvGo3ffJp3P7bq3bjdxj2btj227tu8zf7rJkxUKW0A44F82P8Wnb/Ceo+8h9I/w/qOvw/oG3ff5fihelQJbQH9jmzIvyad30P7jn237dl1x+HwvlJUCn6Afuc2dH+bX
'@thumb+ ufO+bPzYAK0R/ohhQrQJmjYBRQFTDa2toquLm5KZubmwtCxegHoqOjXdPT07/m5OT8TE5O3gwVph8AWjqnuLj4f35+/v/MzMzvERERWlAp2gNXV1dRoO9fZWRkvAbSp0tKSv4nJibWQ6VpDyIjI2NBlqakpKyOiY
'@thumb+ mJB4UEkH3W0NCQBaqEtgBo2ZaysrL/8fHx6dbW1gLAUPiUnZ39H+gwa6gS2oGAgABVYJx/BeIf4eHhqiCx1NTULeXl5f9jY2P7wYpoCYBxXQDyPTAU9kKFGEAhAYqStLS0uyEhIdxQYZoAJqDFR0pLS/8nJSWlQM
'@thumb+ UY3N3dRYDR8KagoOB/XFxcAFSY+iAwMNA8KyvrPxD/AWa7Al9fX3d/f39PYLR4AB1wEeQwYPZcCFVOfQA0vB3ky7y8vP9FRUVwDMoFIPHc3Nz/wPTwEhgiElAt1APAvM8FjOMbIIuADrkIjPeNQLwVhIHBvjkhIW
'@thumb+ E3sFz4DSqYgGLUb/kAs5gnyIfA1P/bx8fHECqMAoAOOwRNoFuhQtQDwNQ/B2Q40JJTQC4TRBQVALNhISg6gCHxGZgb1KDClAOgYQrA4P9VWVkJyus4i1xQGQFMjH9B6oDR0gYVphz4+flJgopfII4ilMDCwsLcgK
'@thumb+ EVHRQUZAsVGgWjYCgBBgYAWIIOP5m7o38AAAAASUVORK5CYII=
