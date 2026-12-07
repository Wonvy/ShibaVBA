'@id fill-with-last-selected-image
'@name Fill with Last Selected Image
'@desc Quickly fill shapes with selected images. [Click] Select one or more graphics first, then select the target shape to fill it with the selected graphics.
'@author Xiaowan Briefing
'@icon mso:ObjectPictureFill

Option Explicit
Option Base 0

Sub bt_PictureFastFill()
    On Error GoTo hexit
    Dim oSld As slide
    Dim oShp As shape
    Dim oShpLast As shape
    Dim oShpR As ShapeRange
    Dim oCount As Long, i As Long
    Dim oPath_Dir As String, oPath_Full As String
    
    oPath_Dir = Environ("Temp") & "\"
    oPath_Full = oPath_Dir & "temp11.png"
    
    oCount = ActiveWindow.Selection.ShapeRange.count
    
    Set oShpLast = ActiveWindow.Selection.ShapeRange(oCount)
    
    Set oShpR = ActiveWindow.Selection.ShapeRange
    ActiveWindow.Selection.Unselect
    oCount = oShpR.count
    For i = 1 To oCount - 1 Step 1
        oShpR(i).Select msoFalse
    Next
    Set oShpR = ActiveWindow.Selection.ShapeRange
    
    oShpR.Export oPath_Full, ppShapeFormatPNG
    
    With oShpLast
        .Select msoTrue
        .Fill.UserPicture oPath_Full
        Application.CommandBars.ExecuteMso "PictureFillCrop"
    End With
    Exit Sub
hexit:     WriteLog "bt_PictureFastFill", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAL2SURBVFhH7ZffT1JhHMb9C/
'@thumb+ pHnDnvmJuWmzPTtWptNbvtyru20lJALculpiK2bopsOi+1pkj+wIGBB1FrubCRlog6awiUqSDC4em873mZRvySPKytHvbs7Lzf9+X5fL97b07WX6G8vLwTMpmsMDs7uzAnJ6dASufm5p7Kz88/yaJFkXCNRgOTyQ
'@thumb+ SDwSCZjUYjzGYzFArFJIsWRTq3WCzIlFQq1a8AZDSELlNqb283sGhRxw4Q5hHc2UBwexXhkJ8tHkhSgHAogN2VEXhnGuGZrscPex9Cfi+ripIUILD5Dm5OAQ9XA49Fjk1zNXYcw6wqSlIA36oebnOV0H0dtXuqGl
'@thumb+ sLT1lVlLQTcNuEYKUQfFuYQi0F2HWOsKooae8AH4Rv3QDvmxZ4Z5uwvdQPPrDFqqIkBYgo5Pcg5HNRoGhlBCCR/gOkBeALhGBb8eLj+nfw4TBbTU9HBvDtBaEefI/SOh3ON45igHOwyoH2gzzsa9+w6tpmK/F1JA
'@thumb+ DSeST8bL0OZ4Tnxfuj0M052Q4gGOLRPW7HlWY9rnUaYVr4wiqxlTLALu3cRsPLGl7h3N0RagJxqWkMY2/XEBZ+vYZFlApwJUodihVaVLRMYOrDV/YvvyslAF8giE7W+eHwwxCXH4xDO+PE4+EF+h7ZV6IcFiD0MM
'@thumb+ eBSAogdh4/PGIK0TyO/qllPNLaUC7sjYaINYmEAOTCJeo82gTiauuEcDFFiLKG5JOICWB6PYl9HkcKj5hAVLTq8cLiSGkSMQGsnAlOzz49SG57dEgypzIJi91FATo6OmIDfHbt0YPld1Lv/rATTaKoZgjy3jkKoF
'@thumb+ LFAVje3KPh6QIQx5tEsVyL2p4kAJ9cfhTVDlGTA+m64NYgLtwbRZ9xCQ8H5imU7MZL3HxmjQ8wzZnh2uFR0zNLLe/9M1d1W9HcP495hxfPJxZx/YkFGv1ibADhc+k0x3G0mAm1tbVZWbQo8q2mVCqNarXaSOiO0+
'@thumb+ TGqwSr2XtXV5epsrJSxaL/eWVl/QR9WqM+6E/ijgAAAABJRU5ErkJggg==
