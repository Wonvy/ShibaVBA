'@id connect-shapes-with-line
'@name Connect Shapes with Line
'@desc Draw connecting lines between the selected shapes.
'@author Xiaowan Briefing
'@icon mso:VisioStraightConnector

Option Explicit
Option Base 0

Sub bt_ShapeConnect()
    On Error GoTo hexit
    Dim oSld As slide
    Dim oShp As shape
    Dim x As Integer
    Dim leftA As Double
    Dim topA As Double
    Dim leftB As Double
    Dim topB As Double
    
    If ActiveWindow.Selection.Type = ppSelectionNone Then Exit Sub
    If ActiveWindow.Selection.ShapeRange.count < 2 Then Exit Sub
    Set oSld = ActiveWindow.Selection.SlideRange(1)
    
    With ActiveWindow.Selection.ShapeRange(1)
        leftA = .left + .width / 2
        topA = .top + .height / 2
    End With
    
    For x = 2 To ActiveWindow.Selection.ShapeRange.count
        Set oShp = ActiveWindow.Selection.ShapeRange(x)
        With oShp
            leftB = .left + .width / 2
            topB = .top + .height / 2
            With oSld.Shapes.AddLine(leftA, topA, leftB, topB).line
                .foreColor.RGB = RGB(255, 0, 0)
                .Weight = 2
            End With
            leftA = .left + .width / 2
            topA = .top + .height / 2
        End With
    Next
    Exit Sub
hexit:     WriteLog "bt_ShapeConnect", Err.Number, Err.Description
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
