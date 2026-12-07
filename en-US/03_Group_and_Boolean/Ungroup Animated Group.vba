'@id ungroup-animated-keep-animation
'@name Ungroup Animated Group
'@desc Ungroup an animated group while preserving the original animation effects on its shapes.
'@author Xiaowan Briefing
'@icon mso:ObjectsUngroup

Option Explicit
Option Base 0

Sub bt_Ungroup()
    On Error GoTo hexit
    Dim oSld As slide
    Dim oShp As shape
    Dim oShpSub As shape
    Dim i As Integer
    Dim ostr As String
    Dim arr() As String
    
    Set oShp = ActiveWindow.Selection.ShapeRange(1)
    If oShp.Type = msoGroup Then
        With oShp
            .PickupAnimation
            For i = 1 To .GroupItems.count
                ostr = ostr & "," & .GroupItems(i).name
            Next
        End With
        CommandBars.ExecuteMso ("ObjectsUngroup") ' 取消组合
        For Each oShpSub In ActiveWindow.Selection.ShapeRange
            oShpSub.ApplyAnimation
        Next
        'arr = Split(Right(ostr, Len(ostr) - 1), ",")
        'oShp.Ungroup
    End If
hexit:
End Sub

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAALrSURBVFhHYxgUwNDQkCUoKE
'@thumb+ gxJiZGGchlhIiSDlxcXCQjIyNVnJ2dhaBCxAGQ5RUVFR+bm5t/ZGVltaekpLglJyd7koITExO9S0tLb3V0dPzMzMxsgRpNHAC5urGx8X9lZeX/o0eP/n/79u3/N2/ekIRfv379v7+//z/QAf+zs7MnQY0mDvj4+H
'@thumb+ ACNbUdOXLk/5cvX/6TC+7du/d/1qxZ54ODg3WhRhMP4uLibCmxHAa2b9++DmokaQAUj6CgpBRs2rRpM9RI0sCoA/A54MePH2+AuWPBgQMHVh48eHDOnz9/nkKlMMCWLVvwpQF2UI4DJnpZKB8BCDjgZERExJSamp
'@thumb+ qnwMS6ecKECV2LFi1ashgNLFy4cGl1dXUnyCx0DCpbcnJyZrW3t/8AlhfXgFayQWyGApAiXA74+fPncWA2XQMqK+bOnfv/8ePHvx49evQdHQPFvz19+vQPyBx0DCpbduzY8R/oCVB58wpoJfEOAIbAg6KiouL58+
'@thumb+ fff/LkCVSUdPD+/fv/W7du/QsMxQyglahFPj4HgMDVq1c37tmz5yiUSza4c+fOH0VFRdLSAAhcvnx5G9D1J6FcssG1a9f+WFtba0KtRQAiHAC0f9QBNHRAdHS0Db7KiKYO8PDw4AUVEsCa7P/nz5+hSlHBzZs3dw
'@thumb+ BLOdo4ICQkRK21tRVcSAB9+f/GjRu/QQph+Pbt23/WrVu3BViQ0MYBoaGhsqDisaGh4R6okDA3N9cAKYJhR0dHLVFRUfn9+/dfhJpDNsDqACgAFY3sECZ2AHTAZag5ZAN8DiAEGEcdMNAOYAC2mi9AzSEbgCojSU
'@thumb+ lJGaiRxANg7vCdPXv2K6ABUKNIB6CSdvXq1X+BnZgaoJGk9cCKi4u3dXZ2/p82bdr/69evo5QTxGBQ2bJmzZr/wKz+v6qq6gPQSLw5DgMAS8o+YHPqPrBltBy9nCAGg/SAfN7S0nIP6Jm9QCNZISYTD5iBmAPCpA
'@thumb+ iAzCDZchoBBgYARTC1dZIS6D0AAAAASUVORK5CYII=
