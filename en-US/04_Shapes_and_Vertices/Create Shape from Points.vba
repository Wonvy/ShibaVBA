'@id shape-from-points
'@name Create Shape from Points
'@desc Create a freeform polygon shape using the positions of three or more selected shapes as vertices.
'@author Xiaowan Briefing
'@icon mso:VisioStraightConnector

Option Explicit
Option Base 0

Sub bt_PointToShape()
    On Error GoTo hexit
    Dim oSld As slide
    Dim oShp As shape
    Dim i, oCount As Integer
    Dim arr() As Single
    
    If ActiveWindow.Selection.Type = ppSelectionNone Then Exit Sub
    If ActiveWindow.Selection.Type = ppSelectionSlides Then Exit Sub
    
    oCount = ActiveWindow.Selection.ShapeRange.count
    If oCount < 3 Then
        MsgBox "Please select at least three points."
        Exit Sub
    End If
    
    Set oSld = ActiveWindow.Selection.SlideRange(1)
    
    ReDim arr(1 To oCount + 1, 1 To 2) As Single
    For i = 1 To oCount Step 1
        With ActiveWindow.Selection.ShapeRange(i)
            arr(i, 1) = .left + .width / 2
            arr(i, 2) = .top + .height / 2
        End With
    Next
    With ActiveWindow.Selection.ShapeRange(1)
        arr(oCount + 1, 1) = .left + .width / 2
        arr(oCount + 1, 2) = .top + .height / 2
    End With
    
    For i = oCount To 1 Step -1
        ActiveWindow.Selection.ShapeRange(i).Delete
    Next
    
    oSld.Shapes.AddPolyline(arr).Select
    Exit Sub
hexit:     WriteLog "bt_PointToShape", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAG5SURBVFhH7ZY7T8JgFIYhMR
'@thumb+ EXFpjYgQUjmjCAZSBh9DIQjQk6EQoYbo7cwkaAv+AgphZaB/8CAynpYtT4F9gcCKGmcfo8nzklKMTtA4Y+yTv0y5uc95yeXiwbQSwWuy4UCo+gh1wuN1OxWBTT6bQUiUSCaGUDFHsajUZkMpmQ8Xg803Q6Jf1+n0
'@thumb+ CAK7SygXaraRpZxnA4JBzHXaCVDTQA7XgZg8HADMA+QD6fF3Vdx5K/UVWVBAKBM7SyIZVKyXTbFUX56dgQXUBJkkg8Hr9BKxvC4XAwGo1e0lHPKxQKnUNxvlar3SaTyWO0rx54GXGVSqUDkzrBo9WTzWa5arV6n8
'@thumb+ lkTvFo9dAQ5XJZWOskNuJ20BClUsncCXMnZpg7YbAxOwGTuEskEkdwuQOy/ZFxZgWxgef5Q/iAqc1m87XRaDzPq91uv8DPruL1ej1oZ8IWFHvHX4oFBEEgTqdzH71M2KbdYr0Fut2uZrfb99DLBNt/AURRNAOwD9
'@thumb+ Bqtd6w3gK9Xu8LAvjRywQbfdSgkE4XjnZsSJblz3q9/uF2u3fRywSrz+fzOByOAzrqecGZnxZ3uVz0ZbRuLJZvGAQG0eWV+1QAAAAASUVORK5CYII=
