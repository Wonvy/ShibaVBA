'@id delete-blank-slides
'@name Delete Blank Slides
'@desc Detects and deletes all blank slides in the current presentation after confirmation.
'@author Xiaowan Briefing
'@icon mso:JotShapeRectangle

Option Explicit
Option Base 0

Sub bt_DeleteSlideBlank()
    On Error GoTo hexit
    Dim oSld As slide
    Dim i As Integer
    Dim counter As Integer
    Dim oPres As presentation
    
    Set oPres = ActivePresentation
    
    For Each oSld In oPres.Slides
        If oSld.Shapes.count = 0 Then counter = counter + 1
    Next
    
    If counter = 0 Then
        MsgBox "No blank slides found."
        Exit Sub
    End If
    
    If MsgBox("Found [" & counter & "] blank slide(s). Delete them?", vbYesNo) = vbYes Then
        For i = oPres.Slides.count To 1 Step -1
            If oPres.Slides(i).Shapes.count = 0 Then
                oPres.Slides(i).Delete
            End If
        Next i
    End If
    Exit Sub
hexit:     WriteLog "bt_DeleteSlideBlank", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAADkSURBVFhH7ZavCoNQFIdPXL
'@thumb+ IIC4I2g8jY2F5jURGjVVBhYTAY+BLmgaCIYQ9jE8EnWNDgny3dXeG05bstnA9+6YTv46YLBLFw5Liue7Vt+yx6juNcLMs6maa5Rj2A7/v3qqpY0zSsrmuha9uWJUnCNE3box4giqJsmib2LYqiGCVJ2qIeIAiCrO
'@thumb+ s6PIsnz/OBAiiAAiiAAiiAAv4voO97PIvnIyAMw2KeZzyLh/+IXjxgh3oAz/NuaZo++WFY6kSuLMsxjuOHrusb1AMYhqGpqnpYnkX0ZFneLXJFUVaoJ4hfAvAGa9dILlA3qO4AAAAASUVORK5CYII=
