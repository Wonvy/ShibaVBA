'@id select-same-line-weight
'@name Select Same Line Weight
'@desc Xiaowan Presentation - Select shapes with the same line weight.
'@author Xiaowan Briefing
'@icon minus

Option Explicit
Option Base 0

Public Sub bt_SameLineWidth()
    On Error GoTo hexit
    Dim oShp As shape, oShpSub As shape
    Dim oSld As Object
    Dim bShp As shape
    Dim oType As Integer
    Dim oLineWeight As Double, oLineWeight2 As Double
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then Exit Sub
    If ActiveWindow.Selection.ShapeRange.count > 1 Then Exit Sub
    Set oSld = ActiveWindow.View.slide
    
    '当前线条宽度
    With ActiveWindow.Selection.ShapeRange(1)
        If .line.Visible = msoFalse Then Exit Sub
        oLineWeight = .line.Weight
        oLineWeight2 = InputBox("Current line weight: " & oLineWeight & "：", "Please enter the new width")
    End With
    
    For Each oShp In oSld.Shapes
        With oShp
            If .Type = msoGroup Then
                For Each oShpSub In .GroupItems
                    set_LineWeight oShpSub, oLineWeight, oLineWeight2
                Next oShpSub
            End If
            set_LineWeight oShp, oLineWeight, oLineWeight2
        End With
    Next
    Exit Sub
hexit:     WriteLog "bt_SameLineWidth", Err.Number, Err.Description
End Sub

Function set_LineWeight(oShp As shape, a As Double, b As Double)
    On Error GoTo hexit
    With oShp
        If .line.Visible = msoTrue Then
            If .line.Weight <= a Then
                .line.Weight = b
            End If
        End If
    End With
    Exit Function
hexit:     WriteLog "set_LineWeight", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAGAAAABgCAYAAADimHc4AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAFDSURBVHhe7dixShxBGAfwmc
'@thumb+ 0JKSwsxMqYRlBs0thohLQWgQTSaCEIYuEz+BCJoPgQFhYixC5XpLOwDClFsMkDBO+8z7l1iqROXBB+P9id+X/bzeywO5MAAAAAAAAAAAAAAAAAAADgWcm1bc0ura3niJ2cYrqWijwZKf2R+Qe/c6Sj6x/fD2t+nI
'@thumb+ DXb95Nxd3wuHQ3xpknFvF1MJrYuv3Z/9W0+W74uTQGvys5r0+8GJy03bnFtfcpx1n7gE5Fir0mcnyoma5F+tSU23KNdG+5KZ/hlzXQsfIH1BuvgMua6d5Vk3Nc1EDHIuXzdh8wt/j2tKyHj22Vrlxez/RW2n3AYN
'@thumb+ TbLfPxrS3z5CLS1Sjfb6Z+f/jXUcSrhdXtnPN+WQ3ztcT/dVOug/LmfxkP/mMJAAAAAAAAAAAAAAAAAAAAno+UHgCMZ0Qz2YHk9AAAAABJRU5ErkJggg==
