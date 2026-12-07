'@id ungroup-slide
'@name Ungroup Slide
'@desc Ungroup all grouped shapes across the selected slides.
'@author Xiaowan Briefing
'@icon mso:HorizontalRegion

Option Explicit
Option Base 0

Sub bt_UnGroup_Page()
    On Error GoTo hexit
    Dim oSld As slide
    Dim oSldCound As Long
    If ActiveWindow.Selection.Type = ppSelectionNone Then Exit Sub
    oSldCound = ActiveWindow.Selection.SlideRange.count
    If MsgBox("You selected [" & oSldCound & "] slides. Do you want to ungroup all groups on these slides?", vbYesNo) = vbNo Then Exit Sub
    For Each oSld In ActiveWindow.Selection.SlideRange
        ShapesUngroupPage oSld.Shapes.Range
    Next oSld
    MsgBox "All groups have been ungrouped"
    Exit Sub
hexit:     WriteLog "bt_UnGroup_Page", Err.Number, Err.Description
End Sub

Function ShapesUngroupPage(oShpR As ShapeRange)
    On Error GoTo hexit
    Dim oShp As shape
    For Each oShp In oShpR
        If oShp.Type = msoGroup Then ShapesUngroupPage oShp.Ungroup
    Next oShp
    Exit Function
hexit:     WriteLog "ShapesUngroupPage", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAFjSURBVFhHYxgFo2AUDDpgZW
'@thumb+ Wl5ujo6AtkMkJEUAC3k5NTgJmZmTSUT7J6gsDf37+hsLDwf2xs7KSkpKRiIC4D4YSEhGIgXgySc3Z2joMqJ1k9QaCjo6NWXFx85PLly/8fPnz4/969e2AMYp8+ffp/WlraFjU1NUmocpLVEwWqqqqmfvv27T86eP
'@thumb+ Pmzf/MzMx6qDI4IFU9QVBRUTH7w4cPUGMQ4NmzZyAD26DK4IBU9QTBqANGHTDqgAF3QGVl5ayPHz9CjUGA58+f/8/KymqFKoMDUtUTBOXl5TO+f/8ONQYB3r59+z89Pb0JqgwOSFWPFwBrL39g2f5q2bJlPzZs2P
'@thumb+ B57dq1X0AYxF60aNHv7OzsB8Aa0AKqnGT1BIGvr29+YmLifX19/QBRUVEdSUlJfRAWEBDQsrGxSUlOTn4MrN2CoMpJVk8MYAdifggTKxAEYlYIEwxIVT8KRsEoGAVIgIEBAAzI+rl1tr3HAAAAAElFTkSuQmCC
