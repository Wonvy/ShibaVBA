'@id unify-group-style
'@name Unify Group Style
'@desc Select multiple groups to sync inner styles using the last selected group as reference. [Click] Sync inner styles. [Shift+Click] Sync styles, position, and size. [Ctrl+Click] Convert text to match the reference group structure.
'@author Xiaowan Briefing
'@icon mso:FormatPainter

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

Sub bt_UniformGroupStyle()
    On Error GoTo hexit
    Dim oSld As slide, oShp As shape, oShpSub As shape
    Dim oShpA As shape
    Dim oShpB As shape
    Dim tempLeft As Double, tempTop As Double
    Dim i As Long, oCount As Long, x As Long, b As Long, xCount As Long
    Dim oShift As Boolean, oCtrl As Boolean
    If isShiftPressed Then oShift = True
    If isCtrlPressed Then oCtrl = True

    If ActiveWindow.Selection.Type <> ppSelectionShapes Then Exit Sub
    If ActiveWindow.Selection.ShapeRange.count < 2 Then Exit Sub
    
    oCount = ActiveWindow.Selection.ShapeRange.count
    Set oShpA = ActiveWindow.Selection.ShapeRange(oCount)
    
    
    If oCtrl Then
        For i = oCount - 1 To 1 Step -1
            Set oShp = ActiveWindow.Selection.ShapeRange(i)
            Set oShpB = oShpA.Duplicate(1)
            With oShpB
                .left = oShp.left
                .top = oShp.top
            End With
            SetGroupText oShp, oShpB
            oShp.Delete
        Next
        Exit Sub
    End If
    
    For i = oCount - 1 To 1 Step -1
        Set oShp = ActiveWindow.Selection.ShapeRange(i)
        If oShp.Type = msoGroup Then
            For x = oShp.GroupItems.count To 1 Step -1
                b = oShpA.GroupItems.count - (oShp.GroupItems.count - x)
                If b >= 1 Then
                    oShpA.GroupItems(b).PickUp
                    oShp.GroupItems(x).Apply
                    If oShift Then
                        tempLeft = oShp.left + oShp.width / 2
                        tempTop = oShp.top
                        With oShp.GroupItems(x)
                            .width = oShpA.GroupItems(b).width
                            .height = oShpA.GroupItems(b).height
                            .left = oShp.left + (oShpA.GroupItems(b).left - oShpA.left)
                            .top = oShp.top + (oShpA.GroupItems(b).top - oShpA.top)
                        End With
                        oShp.left = tempLeft - oShp.width / 2
                    End If
                End If
            Next
        End If
    Next
    Exit Sub
hexit: WriteLog "bt_UniformGroupStyle", Err.Number, Err.Description
End Sub

Function SetGroupText(ByVal oShpA As shape, ByVal oShpB As shape)
    On Error GoTo hexit
    Dim arText As Variant
    Dim oText As String
    Dim oShpSub As shape
    Dim i As Long, oCount As Long
    If oShpA.Type = msoGroup Then
        For Each oShpSub In oShpA.GroupItems
            With oShpSub
                If .HasTextFrame Then
                    If .TextFrame.HasText Then
                        oText = oText & .TextFrame.TextRange.Text & "||"
                    End If
                End If
            End With
        Next
        oText = left(oText, Len(oText) - 2)
        arText = Split(oText, "||")
    Else
        With oShpA
            If .HasTextFrame Then
                If .TextFrame.HasText Then
                    oText = .TextFrame.TextRange.Text
                    ReDim arText(0) As String
                    arText(0) = oText
                End If
            End If
        End With
    End If
    
    'MsgBox TypeName(arText)
    
    If oShpB.Type = msoGroup Then
        For Each oShpSub In oShpB.GroupItems
            With oShpSub
                If .HasTextFrame Then
                    If .TextFrame.HasText Then
                        i = i + 1
                        If i <= UBound(arText) + 1 Then
                            .TextFrame.TextRange.Text = arText(i - 1)
                        End If
                        
                    End If
                End If
            End With
        Next
    Else
        If oShpB.HasTextFrame Then
            If oShpB.TextFrame.HasText Then
                oShpB.TextFrame.TextRange.Text = arText(0)
            End If
        End If
    End If
    Exit Function
hexit: WriteLog "SetGroupText", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAOJSURBVFhH7ZVbSBRhFMelfD
'@thumb+ AIggjqycdeIkqI6GXxIYheQnQreoukBV3DrV13dmd3bnubbS9aUlFB0IUuSj5UPpimybqamtfEtNLUCst01Vwvee3rnO0zFprKSwqBPzjMzDffnP855zvfNzFrrLEa6HS6XRzHHddoNNvo0OoB4kdFURz0+/0Erq
'@thumb+ 8zMzN30lcrj8ViYex2O5FlmUiSRDAIGCtRqVTr6ZTlkZqaGm+1Wm9BeYszMjIO0OEYtVodZzKZrrrdbuJwOCLiaPgMc4fg/RY6denodCaVKAgdPp8vkhkIjOj1+t1arXarIAhPPB4PweznxZ1OZyQAqIA3OTl5HX
'@thumb+ WzNAaChkSvS7ji8fqJzWb7mR2scRNUxIUljxanz7MMwxioi6XRWHBq/6eg5fF0i4N8CHAXs0xCgQzC80IYBGRfAXYXM8bgcAyuA5B5CnWzOPyn1XHthfpDvRVs4VCtODfbKpPRRjsZb5S+thZxHGMRg9FBoDAEkA
'@thumb+ dWlJ2djWNt6enpe6i730MIvQGui0mbavO0qp4yk2PgGd80DoKzL2UyUieRwRqBhMDGm+xksln8HMjnslir7Q3UPRIAlh7LzfP8HVgSH/REPHX7Z/L96riuUqP/YwVb2Re0doWqeTLXJpPJF04y/FyMCEdbqFogky
'@thumb+ 1OMt4gtF+/xBstnD2E2WMQ2Plg00aj8TB1vzBeFRmOoOC3djf5QrP9m820ujCI8vNeThBE+9R882EwcB+G7ZhI3S+MD+Xsya/NDhKutykKKtnsSxcZrefyOZ7PtTtckeaD8hPcirDvaxISEmKp+4XRU8rIc7DmSq
'@thumb+ VXMpw3BTujL8jlMix/zyX/aEo8I6AXFh8A8q7MdJe0nyVDCoJKhg060SRNd5dzEsNKT3NyzmElusxm8z7qcnFUPjixsb+KC35rcysKKtkY7JaJRmkocJ/3mVnhRlpa2nbqbmlU3U6Nh23YgY2GXa8kGm24FKTTR/
'@thumb+ qrLJepi+Xz9JZm73CtOIyN+bsg8FwYqZcI9k1fpfXaw6uaDfTzf8PbJ1kp4QZpZrTh152BQeE4ngmdxQYv/eTf86pIf2YKRKLPBxTHUxKto8TI0qkrR2+F5QI2JfwTIuITkfNCmuksYdLolJXlikYT2xtgH2EQWP
'@thumb+ JwnW3sfZn5GH29OtyUkzZ/rrS2jtTbwt2lzEE6vLq0FRt2BG5rVfRxjTX+Z2JivgMSGTdEEGbLZQAAAABJRU5ErkJggg==
