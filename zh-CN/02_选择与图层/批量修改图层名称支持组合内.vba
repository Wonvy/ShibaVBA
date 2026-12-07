'@id batch-rename-layers-recursive

'@name 批量修改图层名称支持组合内
'@desc 递归重命名所选幻灯片的所有图层，支持普通图形、组合及组合内部图形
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
        MsgBox "请先选择至少一张幻灯片。", vbInformation, "提示"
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
    MsgBox "执行失败（" & Err.Number & "）：" & Err.Description, vbExclamation, "错误"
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
    newName = layerType & " 峭壁 " & Format(count, "00")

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
            GetLayerTypeName = "形状"

        Case msoTextBox
            GetLayerTypeName = "文本框"

        Case msoPicture
            GetLayerTypeName = "图片"

        Case msoLinkedPicture
            GetLayerTypeName = "链接图片"

        Case msoGroup
            GetLayerTypeName = "组合"

        Case msoChart
            GetLayerTypeName = "图表"

        Case msoTable
            GetLayerTypeName = "表格"

        Case msoMedia
            GetLayerTypeName = "媒体"

        Case msoLine
            GetLayerTypeName = "线条"

        Case msoSmartArt
            GetLayerTypeName = "SmartArt"

        Case msoFreeform
            GetLayerTypeName = "自由曲线"

        Case msoPlaceholder
            GetLayerTypeName = "占位符"

        Case msoEmbeddedOLEObject
            GetLayerTypeName = "嵌入对象"

        Case msoLinkedOLEObject
            GetLayerTypeName = "链接对象"

        Case msoCanvas
            GetLayerTypeName = "画布"

        Case Else
            GetLayerTypeName = "图层"

    End Select

End Function
