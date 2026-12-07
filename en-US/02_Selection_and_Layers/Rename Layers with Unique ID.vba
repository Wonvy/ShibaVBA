'@id rename-layers-with-unique-id

'@name Rename Layers with Unique ID
'@desc Generate unique names for all layers on the selected slides based on layer type and Shape.Id, including shapes inside groups.
'@author ShibaVBA
'@icon mso:SelectionPane

Option Explicit

Public Sub RenameSelectedSlidesShapes()
    On Error GoTo ErrHandler

    Dim sld As Slide
    Dim shp As Shape

    If Application.Presentations.Count = 0 Or ActiveWindow Is Nothing Then Exit Sub

    If ActiveWindow.Selection.Type <> ppSelectionSlides Then
        MsgBox "Please select at least one slide first.", vbInformation, "Notice"
        Exit Sub
    End If

    Application.StartNewUndoEntry

    ' 遍历当前选中的幻灯片
    For Each sld In ActiveWindow.Selection.SlideRange

        ' 遍历幻灯片中的所有图层
        For Each shp In sld.Shapes
            RenameShapeRecursive shp
        Next shp

    Next sld

    Exit Sub
ErrHandler:
    MsgBox "Execution failed (" & Err.Number & "）：" & Err.Description, vbExclamation, "Error"
End Sub


Private Sub RenameShapeRecursive(ByVal shp As Shape)
    '@name 递归重命名单个图层
    '@desc 使用图层类型和图形ID生成名称

    Dim childShp As Shape
    Dim layerType As String
    Dim newName As String

    ' 获取图层类型
    layerType = GetLayerTypeName(shp)

    ' 使用图形ID生成唯一名称
    newName = layerType & " Cliff_" & Format(shp.Id, "00")

    ' 修改当前图层名称
    shp.Name = newName

    ' 如果是组合，递归处理内部图形
    If shp.Type = msoGroup Then

        For Each childShp In shp.GroupItems
            RenameShapeRecursive childShp
        Next childShp

    End If

End Sub


Private Function GetLayerTypeName(ByVal shp As Shape) As String
    '@name 获取图层类型名称
    '@desc 根据PowerPoint图形类型返回对应名称

    Select Case shp.Type

        Case msoAutoShape
            GetLayerTypeName = "Shape"

        Case msoTextBox
            GetLayerTypeName = "Text Box"

        Case msoPicture
            GetLayerTypeName = "Picture"

        Case msoLinkedPicture
            GetLayerTypeName = "Linked Picture"

        Case msoGroup
            GetLayerTypeName = "Group"

        Case msoChart
            GetLayerTypeName = "Chart"

        Case msoTable
            GetLayerTypeName = "Table"

        Case msoMedia
            GetLayerTypeName = "Media"

        Case msoLine
            GetLayerTypeName = "Line"

        Case msoSmartArt
            GetLayerTypeName = "SmartArt"

        Case msoFreeform
            GetLayerTypeName = "Freeform"

        Case msoPlaceholder
            GetLayerTypeName = "Placeholder"

        Case msoEmbeddedOLEObject
            GetLayerTypeName = "Embedded Object"

        Case msoLinkedOLEObject
            GetLayerTypeName = "Linked Object"

        Case msoCanvas
            GetLayerTypeName = "Canvas"

        Case Else
            GetLayerTypeName = "Layer"

    End Select

End Function
