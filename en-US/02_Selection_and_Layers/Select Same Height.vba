'@id select-same-height
'@name Select Same Height
'@desc Select all shapes on the current slide that have the same height as the selected shape.
'@author Xiaowan Briefing
'@icon mso:ControlPropertyHeightValue

Option Explicit
Option Base 0

Public Sub bt_SameHeight()
    On Error GoTo hexit
    Dim oSld As Object
    Dim oShp As shape
    Dim sWidth As Long
    Dim sHeight As Long
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then Exit Sub
    If ActiveWindow.Selection.ShapeRange.count > 1 Then Exit Sub
    Set oSld = ActiveWindow.View.slide
    With ActiveWindow.Selection.ShapeRange(1)
        sWidth = Round(.width)
        sHeight = Round(.height)
    End With
    
    ActiveWindow.Selection.Unselect
    For Each oShp In oSld.Shapes
        With oShp
            If sHeight = Round(.height) And .Visible = msoTrue Then
                .Select msoFalse
            End If
        End With
    Next
    Exit Sub
hexit:     WriteLog "bt_SameHeight", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAARwSURBVFhHYxi0gF/NlyfSWk
'@thumb+ 4gICBAydXVVTQqKsrI2dmZLzo62jAwMFAiKChILiwsTNvOzo4/NjbWGCgnFB4ergFUrwoEUkpKSsoiIiJK6BgkrqWlJQu1BjvwrF5f6duy94p3alNihIeNrq+vrzLQ4mB3d3eJmJiYIKAlGqGhoUYRERHuTk5OUn
'@thumb+ FxcaE+Pj6yQAc4eXt72y9ZsuTU5cuXf1y4cOE7OgaJr1y58irQGjaIbWjArXJ9UUDbvv8hvSf++7TsuWtfuVkbKkU0OHz48PX/eMDp06fvA5VhOsATZHn7/v/+rXv/+zZu/x/Ydfi/T/POJ87Fi02gSogBjPv377
'@thumb+ 8MtQsrOH78+G2gOmQH1DC6V28o9Af6PKj7yH+/lt3/fYAOAPGDe48D2TueuFasNoMqJgRId4BBULWcV+2m36H9p/+7V6+74lW3+Ulgx8H/HlXrznvVbXkXMeXSf9eyFZugygkB0h1gGFKhDAp274atlzV9C5XdK1
'@thumb+ efDJ984b9d1oxKm6wZ7kFdR/67la/YD1VOCJDuAIuEdh238pXnDOO6lEB896q1V8Inn//vVDC/FcR3KlyQ7Vy4aAOITQQg3QEmMW1Cav758lAuo3vVGrADHPPmt0PFGDS981SgTEKAnESIClyr1t2KnHXrv23eYr
'@thumb+ gDSABkpAFDQxYdHR1FGRkZUGmlbBpWMdk2tXeTvmdKFqz00tTUFIcqJwRIdwDI8g0bNny4dOkSuLS6cfXSi1tXLjy5duXiWxD/6tWrP2bMmLEOqpwQIN0B0tLSykBL/kDlsYJtQABVTgiQ7gBQ0IN8CpXHCjZt2r
'@thumb+ QZqpwQGHXAEHQAKBFev463Bv2/devWXVDlhADpDgC1UFatWnUVWE/fAUmeO3383LmTR86cOXX8Moh/9uzZu1OmTJkFVU4IkO4AKGAFYpAgu15US79N/qL1ss55cTAxIGYBYmIA2Q6AA4/qdfdi5tz971iwqAcqRA
'@thumb+ og3QGG0S0S5lFNRlAu1srIKLreHMokBEh3gGVSt7ZH5dqH1hnTwJbAHVCwoBnEdy5Z2u5cvGQ3iE0EICMEwA2SPaBm2HOT8HpL9ypQg+T8f9vs6fWO+fMSQyecAbaIlu+FKicESHeAXkiVFLBJ9il0wun/XnWbnn
'@thumb+ rXb3kNag8Cxe75NGz7CWoduZauWAlVTgiQlwiBURDu27L7R1D3UWCjdBe4VezfthfYKAU2zxu2X3QpXUr7BolLxeoI39Y9P0BNc9+m7f+DgY4BRssl25xZClAlxADyHQACrpWrwCERBox336ZdZywKV0pBpYgGBw
'@thumb+ 8evAO1Cys4derUE6Ay7A4AAdfyVfHejbt2uETn+3o7mukB+38qfn5+Iba2thJAOtjFxUUD2AUzAnbHPCwsLKSAXbUIIC0H5DsB+4j28+bN2wwsPcGlKjoGiS9atAiUoEEFH36QCiz9gBYJADunXKAOKdAB7CDa3t
'@thumb+ 6eOyQkhA/IFgWJAdlS5ubmHEAHCIM6qUCtoFIT5ENcmLDl9AEMDADvUAjT9afosAAAAABJRU5ErkJggg==
