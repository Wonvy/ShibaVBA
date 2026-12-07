'@id invert-shape-text-colors
'@name Invert Shape and Text Colors
'@desc Invert or swap the fill and text colors of selected shapes.
'@author Xiaowan Briefing
'@icon mso:ObjectEditText

Option Explicit
Option Base 0

Sub bt_ShapeInvert()
    On Error Resume Next
    Dim oSld As slide
    Dim oShpR As ShapeRange
    Dim oShp As shape, oShp1 As shape, oShp2 As shape
    Dim pWidth As Double, pHeight As Double
    
    With ActivePresentation.PageSetup
        pWidth = .slideWidth
        pHeight = .slideHeight
    End With
    
    If ActiveWindow.Selection.Type < 2 Then Exit Sub
    Set oSld = ActiveWindow.Selection.SlideRange(1)
    
    For Each oShp In ActiveWindow.Selection.ShapeRange
        Set oShp1 = oShp
        If oShp1.width > pWidth * 0.95 And oShp1.height > pHeight * 0.95 Then
            Set oShp2 = oSld.Shapes.AddShape(msoShapeRectangle, 0, 0, pWidth, pHeight)
        Else
            Set oShp2 = oSld.Shapes.AddShape(msoShapeRectangle, 0, 0, pWidth, pHeight)
        End If
        
        oShp1.name = "w" & oShp1.ID
        oShp2.name = "w" & oShp2.ID
        oSld.Shapes.Range(Array(oShp1.name, oShp2.name)).MergeShapes msoMergeCombine, oShp1
    Next
End Sub

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAIXSURBVFhH7ZbNaxNBGMYDgt
'@thumb+ 4l3nLa3nPK3yAePHiXijc9ehC8WA2UIC2mEAiJAakHC4KaJqCWCm2xhbKBbehiiGJjBLWVZPOxzW6SzcrGx5nNpIuhHyO6oYf9wcMw887s+77PssP6PE4NwWDwgiAIE36/X3BLgUCApBAmQqHQeZbWIZlMPikWiz
'@thumb+ 1Zlg03VSgUepFIZJqldchms88wJlKp1AxL65BOpxdY/IBWx0SjZbCZg2VZUBQF1WqVW5VKBe122z6fSCQesLQOowVY/V+4My/iWnQVyn6XrQ7o9/vQdR2aptkjj+he0zTt81wFbJdruD63hklSwOLmF7Y6gDrQaD
'@thumb+ RQr9e5VavV0O0OGuEqILooI/6qgBcbn3ErtclWB7jugNru2d3v7KrQuyauzq7g03eVRcfgwKq8i8vhJWJ9GctbX3FlehmP335g0TE4cH9BIu9+DffIOPVUwo34Bm7G19H7adlxVx0o/djHpak32NpR7M2Ub4qOi3
'@thumb+ df4937PXvuqgPixwpmX27DZN0OebRUPPgaaAGufwUnMexqtNOjxO2AprVQJbfW6E1Gb77h7UfHw7o8TtwOGIbxV53xitsBuplWe1gX/yLPAc8BzwFuBzqdDprNJlRV/a+iz6TuHllAJpN5bkfHAPkDf8jSOsRisW
'@thumb+ g+ny+LolhyS7lcriRJUjkcDt9maf/gDNE5orMui+aguTxOAz7fb7imrdNla3PyAAAAAElFTkSuQmCC
