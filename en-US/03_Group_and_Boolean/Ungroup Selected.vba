'@id ungroup-selected
'@name Ungroup Selected
'@desc Ungroup all selected grouped shapes on the current slide.
'@author Xiaowan Briefing
'@icon mso:HorizontalRegion

Option Explicit
Option Base 0

Sub bt_UnGroup_Select()
    On Error GoTo hexit
    Dim oSld As slide, oShp As shape
    Dim i As Integer, x As Integer
    
    If ActiveWindow.Selection.Type < ppSelectionShapes Then Exit Sub
    Set oSld = ActiveWindow.Selection.SlideRange(1)
    
    '删除所有标记
    For Each oShp In oSld.Shapes
        oShp.Tags.Delete ("select")
    Next oShp
    
    '非隐藏图层添加排除标记
    For Each oShp In oSld.Shapes
        If oShp.Visible Then
            oShp.Tags.add "select", "No"
        End If
    Next oShp
    
    '所选图层添加标记
    For Each oShp In ActiveWindow.Selection.ShapeRange
        oShp.Tags.add "select", "Yes"
    Next oShp
    
    ShapesUngroupPage2 oSld.Shapes
    
    '删除所有标记
    For Each oShp In oSld.Shapes
        oShp.Tags.Delete ("select")
    Next oShp
    
    Exit Sub
hexit:     WriteLog "bt_UnGroup_Select", Err.Number, Err.Description
End Sub

Function ShapesUngroupPage2(oShpR As Object)
    On Error GoTo hexit
    Dim oShp As shape
    For Each oShp In oShpR
        If oShp.Type = msoGroup And oShp.Tags("select") <> "No" Then
            ShapesUngroupPage2 oShp.Ungroup
        End If
    Next oShp
    Exit Function
hexit:     WriteLog "ShapesUngroupPage2", Err.Number, Err.Description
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
