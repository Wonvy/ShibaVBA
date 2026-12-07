'@id delete-selected-slides-offslide-shapes
'@name Delete Off-Slide Shapes
'@desc Deletes off-slide shapes on the selected slides, or across all slides when triggered with Shift.
'@author Xiaowan Briefing
'@icon mso:PowerPointPageSetup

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

Sub bt_DeleteOutsideShape()
    On Error GoTo hexit
    Dim oSld As slide, oSldR As SlideRange, oShp As shape
    Dim pWidth As Double, pHeight As Double
    Dim i As Integer
    Dim counter As Integer
    Dim title As String
    
    
    pWidth = ActivePresentation.PageSetup.slideWidth
    pHeight = ActivePresentation.PageSetup.slideHeight
    
    title = "Delete Off-Slide Shapes"
    
    If isShiftPressed Then
        Set oSldR = ActivePresentation.Slides
    Else
        If ActiveWindow.Selection.Type = ppSelectionNone Then
            MsgBox "Please select the slides containing the shapes to delete first, then click again." & Chr(10) & "(To delete off-slide shapes on all slides, hold [Shift] and click again.)", , title
            Exit Sub
        End If
        Set oSldR = ActiveWindow.Selection.SlideRange
    End If
    
    For Each oSld In oSldR
        For Each oShp In oSld.Shapes
            With oShp
                If .left < 0 And .left + .width < 0 Then
                    counter = counter + 1
                Else
                    If .left > pWidth Then
                        counter = counter + 1
                    Else
                        If .top > pHeight Then
                            counter = counter + 1
                        Else
                            If .top < 0 And .top + .height < 0 Then
                                counter = counter + 1
                            End If
                        End If
                    End If
                End If
            End With
        Next
    Next oSld
    
    If counter = 0 Then
        MsgBox "No off-slide shapes found; nothing to delete.", , title
        Exit Sub
    End If
    
    If MsgBox("You selected " & oSldR.count & " slide(s) with [" & counter & "] off-slide shape(s). Delete them?", vbYesNo) = vbYes Then
        For Each oSld In oSldR
            For i = oSld.Shapes.count To 1 Step -1
                With oSld.Shapes(i)
                    If .left < 0 And .left + .width < 0 Then
                        .Delete
                    Else
                        If .left > pWidth Then
                            .Delete
                        Else
                            If .top > pHeight Then
                                .Delete
                            Else
                                If .top < 0 And .top + .height < 0 Then
                                    .Delete
                                End If
                            End If
                        End If
                    End If
                End With
            Next i
        Next oSld
    End If
    Exit Sub
hexit:     WriteLog "bt_DeleteOutsideShape", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAFpSURBVFhHYxgFgw7oRFYI6P
'@thumb+ kX+0C5VAeaIYWCeM3X88/nN49p7TMMLo82CCmLpCoOLo0wiajNN4tpK4ZahwlMo+p5VXxLvaFcGgAfTm3/ctQQUHVNUTCJqPc1DKv1EbcOFvH1dVXIzs7wzsjI8KAmzsrK8oyPj3e31tERgFoNAdpOyWImkQ0lhj
'@thumb+ ENCXymHrzLli098P79+/9v376lKn737t3/R48e/W9ubCyFWo0A+kGlDlrhNRog9uHDh2/+pyGYMWNGN9hSZGAYUuGuF1FjAGIfPHjwMlQtTcD06dPbwZYig1EHjDpg1AGjDhh1wKgDRh1gFFblphdVrw9iA9sDV6
'@thumb+ BqaQKA7YEOsKXIwDCsyscwot4YxN6xY8c9qFqagP7+/l6wpTCg6hKrYRJZX2kcUVcgZOAn2d7emrN169ZtW4AASG+mIt6ybNmyTcC2oS3UaigIDGQCkkBsy8xQU8MIERwFo4AegIEBAIo2/RMqqNMwAAAAAElFTk
'@thumb+ SuQmCC
