'@id select-same-type
'@name Select Same Type
'@desc Select all shapes on the current slide that have the same type as the selected shape.
'@author Xiaowan Briefing
'@icon mso:GalleryAllShapesAndTextboxes

Option Explicit
Option Base 0

Public Sub bt_SameType()
    On Error GoTo hexit
    Dim oShp As shape
    Dim oSld As Object
    Dim bShp As shape
    Dim oType As Integer
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then Exit Sub
    If ActiveWindow.Selection.ShapeRange.count > 1 Then Exit Sub
    Set oSld = ActiveWindow.View.slide
    
    With ActiveWindow.Selection.ShapeRange(1)
        If .Type = msoAutoShape Then
            oType = .AutoShapeType
        Else
            oType = .Type
        End If
    End With
    
    ActiveWindow.Selection.Unselect
    For Each oShp In oSld.Shapes
        With oShp
            If .Visible = msoTrue Then
                If .Type = msoAutoShape Then
                    If .AutoShapeType = oType Then
                        .Select msoFalse
                    End If
                Else
                    If .Type = oType Then
                        .Select msoFalse
                    End If
                End If
            End If
        End With
    Next
    Exit Sub
hexit:     WriteLog "bt_SameType", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAOfSURBVFhH1ZV7SFNRHMcX0R
'@thumb+ /Wn/5hFEL914ssMvojMexpadELH9kDilITsVyaD9KgrGlkaPMxNE1dma3Z7nSGm5oJNW8K29SZW5jT2qb21mhX593tbPtdxJx7+Yg+cODe8/p8zzn3wZgHFkFZODz2390QnVOflM1vE5bWyRQPX8i68rD25uQHLV
'@thumb+ nbIkt2Q7e5Z/Upjvd1Ll7cqNCSE9R0SFTw91+pO3zZC6/gW74wbM5YFseWFCl7P6mNhlEZaSQ0Vq1tMLz/x96kZyEwdipHmXnBBcL2xwUCKTev2onCf81l18iri2plokJ+Cy+lUPTkdn4ly2QyjYPPJg0KHeEXW7
'@thumb+ 4PtJPE5wrSoI9baEdM1PWC6scmE/kbqmakVKzsZWy57AlqK8yc54nQ7hYfBn9SNznPK1AAA1TNyKiRoi7ck6SC2spsA/TqnQ9g5lFjtwJpl1jtiIUO8KZbb1gTkr0Z9HNxBCMuBdB8GaMC40uPg352AdCTT2i/E9
'@thumb+ SNQgHX2QC6ERIFKD4BevcDkCSJFdQpz75W6vlZJTXVKAABTXZR635RAXGcg6B3LwBa+dMo9qsrRRJ1b2imOINdjsVAk0OaFB+/ee1JXQV61wOgT2xVWKbkUnOHbsR8j6uHiZN36lPHjWSFpYMDOHWKelBbcSWAee
'@thumb+ VmeRPIaVrVw2MRWeIUo4MQfV8M1JF0wTFQW3E2ADrzqrDb9dPkNG96hoiIrIYUI0mWQ9U0WJWtGFJO/V07E8Cycotca1NOI1UNEeGZDcm2dqKsUdXB8E9fCdpJHAUwrzyEJY572an7CVV2kfYMGcJZluOw7MTQL4
'@thumb+ piC+Vixm6WNyinYi8AkvPMcrTtTslppKphw8X8ljQR/oEdk/eSiTSLrTYbJN7HkmDcFEjSxAtzQ06Dqz8b/S7zYkEzM+ducBNw1SD59p12Au/+NNGmGpxQ9g13xHJaUpo69A5/sfbo/DhKhWTUxIPKNsv9L3h67E
'@thumb+ lev3Q7c+0SVDwCEtcxNp5esesq71Bt24Ddh84RzV368aPp2BlQuc6mKG4g1qr5BvO5hESuNexkPg2FqdzH53zpAYFU8x3mdQqJXGfYweTPXk6zKfLRfiHe71QIiUxLBCTwwmDo3LExqiwIwzU/wGMT8XzJaXyiKw
'@thumb+ 4I3/bbfC3Rmc+vnMY3ujz47xBiuXZsQeQ0W2Mqg0TtA5YQ6ENF7Ep8Fg5NC0fQNcHhXFFPXwSr7jRU/QM8z3jB1f8Ig/EHzI2ZJCjm+fAAAAAASUVORK5CYII=
