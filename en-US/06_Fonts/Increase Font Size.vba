'@id increase-font-size
'@name Increase Font Size
'@desc Increase font size (ideal for titles). [Click] Increase by 1. [Shift+Click] Increase by 10. [Ctrl+Click] Increase by 0.1.
'@author Xiaowan Briefing
'@icon mso:FontSizeIncrease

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

Public Sub bt_FontSizeIncrease()
    Dim oUnit As Double
    If isShiftPressed Then
        oUnit = 10
    Else
        If isCtrlPressed Then
            oUnit = 0.1
        Else
            oUnit = 1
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAALASURBVFhH7ZVLaFNREIYDPn
'@thumb+ ZiFyK4UVoqRBSxYMA8WgyJDd4bE2JK3m3zfpY0b3e2iiASERsEBXEn7nzSluKuYhcKiguXdlMsCuKiaqlC5fjPZQpFgos2N7jIB4eT+8+ce2bmzD3RdGg1+uHrJ6TJmeemVMPAUvvQR+tH7ZOzHzyNt0K+NPtRn7
'@thumb+ h5kk3qcyp89Zg8ObPori+Ic5fnxPn6S4FglvtTDR27qIcxe8soXXz2lTJ3XZvHeKHMnqk3Qp6YXh3I3bayqzoY4jdMZ8r3o+bcHf/mMYAxWH0Q6U83zOzaYXvodLo9Q0NDJb/ffwGjJknSQTa1h2Aw6CuXy6JUKo
'@thumb+ larSYikcgVNrWHWCz2pFAoiGw2K8bHx0UikXhvs9l2s1ldZFnuTaVS32jzdDq9kMlkfo+NjQkcxVl2UZfR0dEKlR5BfPH5fBLmz3Qc4XD4HruoR19f306U+3W1WqWyz5KG+TEFgHnZ7XbvUxzVwuv1mqj0xWKRMs
'@thumb+ 6TNjIykqQ+oIHfYcVRLbDpFGVLPYAz7yUNPdGN5xU6FjTnjOKoBtioCxstVSoVKvccywp4nqYA0JQ/cD8cYbm1hEIhbz6fV0qNTGMsK6AxA2SjIHAnTLDcWqLR6EPu/lWXy2W1WCzdZrO5h2aHw3Ea+nfqjXg8/k
'@thumb+ 6r1e7iZa0BzXeYykvfO+b1ZDK5irKvYfykmZ5Jz+VyyuXk8XgsvLQ10Le/+eajTP8epJOd/HBCd3lpS9iBF76iTZDlWiAQKCFDFMXr3xj0jP+HDOwrFAAqsuR0Ovfy+u2BDftx3a5TACj3PMtNgf0R+VFDIqAgy9
'@thumb+ sD2U/RSykz3ANFlpuy8aVwsE9Z3jpWq/UAXrRCf7no8l8odw+bmmI0Grvg/4n8UTVqxuNs2hp2u30/XjKMzAKYB1n+J/AzUPlxdCH0wSGWO3T439Fo/gAPlV6o5CRr4AAAAABJRU5ErkJggg==
