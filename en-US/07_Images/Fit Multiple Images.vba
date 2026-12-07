'@id fit-multiple-images
'@name Fit Multiple Images
'@desc ShibaPPT - Fit Multiple Images
'@author Xiaowan Briefing
'@icon mso:PictureFitCrop

Option Explicit
Option Base 0

Sub bt_PictureFitCrop()
    On Error GoTo hexit
    SelectShapeFillCrop False
    Exit Sub
hexit: WriteLog "bt_PictureFitCrop", Err.Number, Err.Description
End Sub

Sub SelectShapeFillCrop(ac As Boolean) ' True 填充 False 适合
    On Error Resume Next
    Dim oShp As shape
    Dim oSld As slide
    If ActiveWindow.Selection.Type = ppSelectionNone Then Exit Sub
    
    Set oSld = ActiveWindow.Selection.SlideRange(1)
    
    For Each oShp In ActiveWindow.Selection.ShapeRange
        oShp.Tags.add "Fill", "Y"
    Next
    
    ActiveWindow.Selection.Unselect
    
    For Each oShp In oSld.Shapes
        With oShp
            If .Tags("Fill") = "Y" Then
                .Select
                If ac = True Then
                    Application.CommandBars.ExecuteMso "PictureFillCrop"
                Else
                    Application.CommandBars.ExecuteMso "PictureFitCrop"
                End If
            End If
        End With
    Next
    
    For Each oShp In oSld.Shapes
        With oShp
            If .Tags("Fill") = "Y" Then
                .Select msoFalse
                .Tags.Delete ("Fill")
            End If
        End With
    Next
    Exit Sub
hexit: WriteLog "SelectShapeFillCrop", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAOWSURBVFhH7ZZdSJNRGIBPEX
'@thumb+ kRQUFGeaEQdeVFellgkrg2zPyb6MzNzT+CECooi7QRpVhKeRMFRSYyBKHCNv+dTec2zX5my5musqIytSwz7Vd9e8+3M9oRP9N+rtoDLzvve7bzPvu+8+2M+PDhQyaTrZTL5Ws8IZVK12B5iXuWLMWg4z8JugYJDQ
'@thumb+ 1dFh8f7+/dKzw8fAXRaDR5CQkJysTERCUW0+Li4lLx/X7V1dUFLpfL6XA4HvxuUPr6+pwVFRV7AwMDV6GABvuoaC/aMyMjo4RgcR01nI3Var0KfwmDwXCGLcuBX3YTyczM3MpyDovFomOfXzBTn98DzEyz7Cd6vb
'@thumb+ 6ILcuRnp4uJyqVKoTlHIsRmP42CWPOKhgxn4Axhw6mv35kM27EBJRKZSSJjY0NYjnHYgQ+veqCIeMhGGnVwmvjQZh4bmYzbsQE8PYHk+zsbBnLORYl8LobBXJh2JQniEy+7GAzbsQEsrKy9hCJROLPco7FCMxMfY
'@thumb+ PxR/XwtrMUPvTrYeb7FzbjRkwgKioqkG5CKcs5fmcTzkxPsRHPPFcgmyQnJ29gOYeYwLPhcXg1OsGyhSEmkJSUFEp3YjDLOeYS6OwbhriTjZB82giOp6Os6qZ74C3ce/KGZTxiAmlpaWH0WdzGco7ZArf6sXlBI0
'@thumb+ jyayEyrwaSTjVDz/N3wlxbzyBEHa8DqbYWGu6+EGreiAlgbwWJiIhYy3IOb4HbrhGIL2yEHcdqIeZEA+zCiMyvAeWZm2DtHYKcCxYIP2IAmbYOReqh2c5LiAnguRNEN2E0yzmsTODu4zeQUNgEEq/mNOiYXg0F3o
'@thumb+ 7zdU7QlLYKgh4Jo/2l0JwyzybMITExMetZzmG/3anrH/oE8qJmoZF3c++gYupSE1xqeAjqsyZBQooSO1HC5BgUBGpEBPBA2ih6FlgtVt2xKidsP2oQbe4J2pQ2v9iIEijjkYjGuTsDY2BqrhfbA3KiVqs3s5zDbL
'@thumb+ boDlbcx3urFxacL2gz+r6UYiOcq3HC7pIWiMCNuuXQDSi41gttLXMLCGeB+O+A7Xq5bRT2l3dDru7BL+Mwxr4r3VB8wwVNPe9AW9ULOZftcN1Or0BDKVuWQ6FQhJDU1NQDeCjsxvuRQl/xjFbgnF9lZeX+js6u+t
'@thumb+ Z2i2GhYcZoMrUbbLYODJtQo2uUlZWlBAQErMb1Vd698M+QloosCQsL88NHYrknaPEfwPWhY1b34eO/hpAfdhwOfU/aYkQAAAAASUVORK5CYII=
