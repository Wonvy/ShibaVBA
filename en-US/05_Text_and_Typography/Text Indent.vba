'@id text-indent
'@name Text Indent
'@desc Toggle first-line indentation on selected text boxes.
'@author Xiaowan Briefing
'@icon mso:IndentIncrease

Option Explicit
Option Base 0

Sub bt_IndentIncrease()
    On Error GoTo hexit
    Dim oSld As slide
    Dim oShp As shape
    Dim oMargin As Long
    Dim ohas As Boolean
    Dim y  As Integer
    Set oSld = ActiveWindow.Selection.SlideRange(1)
    
    For Each oShp In ActiveWindow.Selection.ShapeRange
        With oShp
            If .HasTextFrame Then
                With .TextFrame.TextRange.words(1)
                    .Text = "Shiba" & .Text
                End With
                
                oMargin = .TextFrame.TextRange.words(1, 2).BoundWidth
                .TextFrame.TextRange.words(1, 2).Delete
                
                ' 首行缩进
                For y = 1 To .TextFrame.Ruler.Levels.count
                    If .TextFrame.Ruler.Levels(y).FirstMargin = 0 Then
                        .TextFrame.Ruler.Levels(y).FirstMargin = oMargin
                    Else
                        .TextFrame.Ruler.Levels(y).FirstMargin = 0
                    End If
                    .TextFrame.Ruler.Levels(y).LeftMargin = 0
                Next
            End If
        End With
    Next
    Exit Sub
hexit:     WriteLog "bt_IndentIncrease", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAALqSURBVFhHYxgFo2BQADk5Ob
'@thumb+ aIiAiD+Ph4o+joaENaYpAdQLu0oFZDgI6ODhdQMiAuLi44JiYmiJY4ISEhBOgAd6C1jBDbhzJwdnZWDAoK8gkJCXEnAXv5+fnZArVjhoBhSDmfRUKvjmFAiZJheLWSrm+xAlQKK3B3d5cAGmgRGBhoQiwODg428/
'@thumb+ X11YUagQr0QqqkXMtXHvRr2f3fq3bzD5/G7V/dq1a3QaXpA6zTOmS96jadDe0//T+gff//oK7D/73qtkyCSqMAR0dHNX9//0hgkAYTi4Hqw4AhgD8RGgZWSXjWbToe1H30Pyg0grqP/Peu2zpPQyOEFaoEDFxdXb
'@thumb+ mAKVoyNDRUnFgMjAYJYDSIQI3ACzg8qtfvDGjbD3TELqAjjgJDYtMqHddiLqg89YC2T56YS9Gi+W7lq5a6li1bAsYlS+e4V6zaDQoB36ad/32bd/4P7jn237N20zbzkHpBkD4nJydNYC6IB+JIEnAMMCp8gdoRUW
'@thumb+ AeWaPiD7QotP8U2BIYDuw4CLR8BxLe+T+k9/h/z5oNJy0yukWBWhltbW2ZScVAfUxgi2HANLxCFeRTQg7wa4ZEhUfVug3myfWC5ubmHKD4BCYsIWJxZGSksLe3twDUagjQDCkUtM+Z1excuLDDMW9+Owg75M2pcy
'@thumb+ tbsQgY9H9BwQ9OjF1H/7vXbJgN1ALyBagc0AKWA8lAHEMCTgA6xB+oHTUUsAFg9tvi37bvv3/rnv+BnYf/e1Rv7IdK0RZYJs7h8W7YthMU3P6te/8HAKPCs2ZjE1QaDnx8fMRiY2ON0Ws8fBhrbYgMvNsPC/g07d
'@thumb+ geNukcOP+DQsCjbmMZVBoFBAQEqAJr0FBstR4uTKg2ZHQpXVrrXbf5mWfN+jtedZtvuVdvyILK0QeAKiQgxQ7EbECMUvKhA6rXhqQCT09PcaCB1KsNBwyAmmTAYAkAujAEVmvRCgOLAMzaEGgxE6ymojUG1Z7E1o
'@thumb+ ajYBTQATAwAAAxXD9W1bHufQAAAABJRU5ErkJggg==
