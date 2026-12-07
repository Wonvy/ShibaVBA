'@id reset-text-margins
'@name Reset Default Text Margins
'@desc Reset internal text margins of selected shapes to PowerPoint defaults.
'@author Xiaowan Briefing
'@icon mso:ConnectionPoints

Option Explicit
Option Base 0

Public Sub Run_bt_TextMarginDefult()
    bt_TextMargin "bt_TextMarginDefult"
End Sub

Public Sub bt_TextMargin(controlTag As String)
    On Error GoTo hexit
    Dim oShp As shape
    Dim bShp As shape
    
    If ActiveWindow.Selection.Type = ppSelectionNone Then Exit Sub
    For Each oShp In ActiveWindow.Selection.ShapeRange
        With oShp
            If oShp.HasTextFrame Then
                With oShp.TextFrame
                    Select Case controlTag
                        Case "bt_TextMargin"
                            .MarginBottom = 0
                            .MarginTop = 0
                            .MarginRight = 0
                            .MarginLeft = 0
                        Case "bt_TextMarginDefult"
                            .MarginBottom = 3.6
                            .MarginTop = 3.6
                            .MarginRight = 7.2
                            .MarginLeft = 7.2
                    End Select
                    
                End With
            End If
        End With
    Next
    Exit Sub
hexit:     WriteLog "bt_TextMargin", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAATgSURBVFhH1Zd9TFtVFMDrPt
'@thumb+ SpM35t4mTM6SCAldAJMoGWUaDv9b3iaMp3i4CkQMaHIBMp/Xiv4hgJREe2DOZwDKxzbC1taV9Lpm4uS9Q//GNL9A8TY4guSjJMFt32L57bnS4QHqzpWIK/5KY9956ee+7HOfdU8r9DZXLuZTjfEYXxiBS7JLTJ1c
'@thumb+ ZyPpNU3/EYdj04KIunUPNhcI7h/MG8rsl42jzZqLEH/2V5YVxmPL4J1aIjJSVlSzFQVlZmKCkp0ZNWWlpapdVqy6RS6VNERy7n1tNWt5G1B2dg4p/h8xpM7sxpGNoRMgIUFBRkgo3qsA0waSA2VSpVOqqIQyY3Go
'@thumb+ 1X9Hp9H7R+0gwGw8fQ3RsfH78N1UKwfMChG/huHpz4W231ZmJ3CJqmK+F3g2EbxF5tbe1EdXW1C1XEIautqKjoQ3FZ1GZ3qYYP/oK7MMvahJPK1hNbcViU9PT0ZLA9jqI4ZLvA8wEURaGsbhXLB/9iOf9lVdfZ3b
'@thumb+ TF2wlO3GZswrD87dFHUG0JLMvuBgfGUBQnUgcYm98hbx4Kn+cG2BEOdqFXqu9fNgrUavXr93SAHAHwCYrLk5i4Eb+FWQ9t3Z2v4sC9SIO74EBRnKKionJw4hCKq4pSqZTpdLoTKIpDQi0hIeEFFFeVmJiYTcnJyd
'@thumb+ tRXGPQpnNKqttVFyOThTPZRqrbXa0yeymUoyK/dWw7bfM3K5qG76btvW2OTMY2VZ/XNPYMdkGI2Hx8oT14kzZ7PshoG3iUNrmbIbT+gXTbjypRQXe7Mlh74BpEzdd79o/EKQ+cfg2y5hUI46u5B758GdUkEkXLpy
'@thumb+ 9CHJ+GSf9g+IAHnJlhef+kvGP8JVSJijiq5WHK7K4nTsCkFzX2wA8wx6+UaVIr0WoXR42yfWIbKP6oG/ge0uv0T4s8vE9Yu9Cz79DF+cKe8/Ms72vE7sXQNm8xTPzbWz3nb4KXv6stviocui8KYBdh9V54QW9D6r
'@thumb+ 4Fi/wsq2XwORy+A23x6GBwluGFC7R1SsNyAQGcmGPMUwZUiYqcd0d3wJlPa+zCnNrqaYBHy6ThA7cY3n9K1T7xNKqR1fs6WU74RtF4LJXIWQ2DSXBxpsnlDClECd3lSoNX8zJlcrZi1zpY7EcaXoBa4oud2AcvVe
'@thumb+ Xg5oy6w4tes4yyg1uhwHgSxaiQyYwb5G3DMZLY2LuPVGJO8eM5+0efX3IJ1wT5+flZpJhAcVXJzs7eCbbFIyAMPEQ18BwfRXFVYRjmjcrKyrMoihNJPZDbMRKn6nJR5CyxS6Js+1ymNjkzyZlj1xIiqgcicUDN+a
'@thumb+ qgHLuutrgtRM5tH0+BsL0KGVRIbx7cHFISISIHSPUKRcOK9YD8vZOxUP2cgYQyCzF+GD6/hTZDWSC9WiwPodoSoFJ+tby8/BSK4pCKqKamxgWXJZV4TBqpZCiKkpH3HNUkivrjz0J2E4r6LpGq+AbDeUtwKAS5cO
'@thumb+ TMF9hIhcXV3bMqJnU7cYBsVbiRMopUMklJSXGoBvfAEQcOfLWv9wJ5N24wNu87OBSC3HZy4RbYGSWTw3+DblSJnvz3nbtIeoXU/SdjnTJD+vbDEVyHDFdrWeEIVg0ow/XkzFVdziYi59QdfYXhhEuQct1v1o48EV
'@thumb+ J6kOxpPLYlr+NMWuyC9KpoGNpFdZ5LXpvpdUUkkv8APMfzC2xtiQgAAAAASUVORK5CYII=
