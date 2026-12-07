'@id sync-selected-vertices
'@name Sync Selected Vertices
'@desc Synchronize the positions of selected vertices across shapes.
'@author Xiaowan Briefing
'@icon mso:ObjectEditPoints

Option Explicit
Option Base 0

Public Sub bt_SyncSelectPoints()
    On Error GoTo hexit
    Dim oShp As shape
    Dim oSld As slide
    Dim oshpName As String
    Dim oNode As ShapeNode
    Dim currXvalue As Double
    Dim currYvalue As Double
    Dim i As Integer
    
    Set oSld = ActiveWindow.Selection.SlideRange(1)
    For Each oShp In ActiveWindow.Selection.ShapeRange
        With oShp
            If Len(.Tags("PointIndex")) > 0 Then
                i = Int(.Tags("PointIndex"))
                oshpName = .Tags("PointParentShapeName")
                oSld.Shapes(oshpName).Nodes.SetPosition i, .left + .width / 2, .top + .height / 2
            End If
        End With
    Next
    Exit Sub
hexit:     WriteLog "bt_SyncSelectPoints", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAALdSURBVFhHYxgFo4AU4FQwv8
'@thumb+ elfPky86A8lcTERBFScG5urkhcnD+/fc70bJ+mHSttU3ssocYSBgsXLhQqy892c69c+yl00oX/bpEFUTmZadEZGRkxxOLMzMyE1LhwV+eSpTvjF7/475g9IxVqPH7Q3d2tMGPGjBwgrW0aP9HdIXdWlIB9FjdUmm
'@thumb+ Rgn9zs7l88vd48vF4eKoQbdHV16ff29mbXd3ZKQoUoAlOmTBGf3NuRsLg+WhoqhBtMnjzZvr+/P62+vp4XKkQR6OzsVAGalwt0hDJUCDcA+joAiKOBQc8CFaIIAC037unpySouLhaFCmEHdXV1rMC4jgEGvR9UiG
'@thumb+ Iwa9YsR6CvU4CWc0GFsIP/+xiY582eETdx4kQ7qBDFABiKQUAcuXLlSiaoEHZgGFCi5JvdlR9b0EgVn69atYoVGIqxwGD3hgrhBw65M5ti5z/6b5Mzrw8qRDZYObtXEBTkkyZNsoEKEQaWyb0h3g3b91imTUiACp
'@thumb+ ENcrPS3MvLiwygXOJBhKelI5RJNrBJn5Ti33HkhkXajByoEPEgE1i0hoSEsEK5ZAG77OlVoZMu/rfJndMGFSIepKamRrq7u7NBuWQBVZ9C4ejc+uSU4iYjqBDxgBoOAIENczolp0+ZlNbe3k6aI6jlABAAFd/A8i
'@thumb+ QRWJwTlw1BgJoOgIG+vj4/YFkQDyyKeaBCuAEtHAACoHoAVKMCCyYlqBB2QCsHgAAwSqSnTp2aCQwR3IVTVnp6VGqqIVVqP2wgLi6OHVTDTpgwIejKlVWY2d3P290ZSNHMATDQ09HhlpYYaw3lQgCoBAvoOHzdLm
'@thumb+ NSZUFWihaw6jQqKCgwpCYGmZmXHqlilTO31b/94C2bjAmIHAIqwSKmXQE2FKdNL8pOcQMqDi4sLAyiJi4rKwsuzIy1cy5avCZi6qX/9lnTYqDWQ0ow87guXaXgXBGoEM2AXkiVFMguQ+dUPqjQKBjRgIEBAO1jXf
'@thumb+ QReZqaAAAAAElFTkSuQmCC
