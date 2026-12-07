'@id batch-rename-layers-recursive

'@name Batch Rename Layers Recursive
'@desc Recursively rename all layers on the selected slides, including regular shapes, groups, and shapes inside groups.
'@author ShibaVBA
'@icon mso:SelectionPane

Option Explicit

Public Sub RenameSelectedSlidesShapes()
    On Error GoTo ErrHandler

    Dim sld As Slide
    Dim shp As Shape
    Dim nameCounters As Object

    If Application.Presentations.Count = 0 Or ActiveWindow Is Nothing Then Exit Sub

    If ActiveWindow.Selection.Type <> ppSelectionSlides Then
        MsgBox "Please select at least one slide first.", vbInformation, "Notice"
        Exit Sub
    End If

    Application.StartNewUndoEntry

    ' 遍历当前选中的幻灯片
    For Each sld In ActiveWindow.Selection.SlideRange

        ' 每张幻灯片单独统计名称编号
        Set nameCounters = CreateObject("Scripting.Dictionary")

        ' 递归处理幻灯片中的所有图层
        For Each shp In sld.Shapes
            RenameShapeRecursive shp, nameCounters
        Next shp

    Next sld

    Exit Sub
ErrHandler:
    MsgBox "Execution failed (" & Err.Number & "）：" & Err.Description, vbExclamation, "Error"
End Sub


Private Sub RenameShapeRecursive(ByVal shp As Shape, ByVal nameCounters As Object)
    '@name 递归重命名单个图层
    '@desc 修改当前图层名称，并递归处理组合内部的图形

    Dim childShp As Shape
    Dim layerType As String
    Dim newName As String
    Dim count As Long

    ' 获取图层类型名称
    layerType = GetLayerTypeName(shp)

    ' 获取当前类型的编号
    If nameCounters.Exists(layerType) Then
        nameCounters(layerType) = nameCounters(layerType) + 1
    Else
        nameCounters.Add layerType, 1
    End If

    count = nameCounters(layerType)

    ' 生成新名称，不保留原名称
    newName = layerType & " Cliff " & Format(count, "00")

    ' 修改当前图层名称
    shp.Name = newName

    ' 如果是组合，递归处理组合内部的所有图形
    If shp.Type = msoGroup Then

        For Each childShp In shp.GroupItems
            RenameShapeRecursive childShp, nameCounters
        Next childShp

    End If

End Sub


Private Function GetLayerTypeName(ByVal shp As Shape) As String
    '@name 获取图层类型名称
    '@desc 根据 PowerPoint 形状类型返回对应的中文名称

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
