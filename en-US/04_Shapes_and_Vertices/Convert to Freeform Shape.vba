'@id convert-to-freeform
'@name Convert to Freeform Shape
'@desc Convert selected standard shapes into editable freeform vertex shapes.
'@author Xiaowan Briefing
'@icon mso:ShapesMoreShapes

Option Explicit
Option Base 0

Sub bt_ShapeFree()
    On Error Resume Next
    Dim oShp As shape
    Dim oShp1 As shape
    Dim oShp2 As shape
    Dim oShpR As ShapeRange
    Dim oSld As slide
    If ActiveWindow.Selection.Type < 2 Then Exit Sub
    Set oSld = ActiveWindow.Selection.SlideRange(1)
    For Each oShp In ActiveWindow.Selection.ShapeRange
        Set oShp1 = oShp
        Set oShp2 = oSld.Shapes.AddShape(msoShapeRectangle, -10, 10, 5, 5)
        oShp1.name = "w" & oShp1.ID
        oShp2.name = "w" & oShp2.ID
        oSld.Shapes.Range(Array(oShp1.name, oShp2.name)).MergeShapes msoMergeSubtract, oShp1
    Next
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
