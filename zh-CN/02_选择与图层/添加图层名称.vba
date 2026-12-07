'@id add-layer-name-suffix
'@name 添加图层名称
'@desc 为所选幻灯片中每个图层名称末尾添加指定后缀（若尚未包含）
'@author ShibaVBA
'@icon mso:SelectionPane

Option Explicit

Public Sub AddSuffixToSelectedSlides()
    On Error GoTo ErrHandler

    Dim sld As Slide
    Dim shp As Shape
    Dim suffix As String

    If Application.Presentations.Count = 0 Or ActiveWindow Is Nothing Then Exit Sub

    If ActiveWindow.Selection.Type <> ppSelectionSlides Then
        MsgBox "请先选择至少一张幻灯片。", vbInformation, "提示"
        Exit Sub
    End If

    ' 用户配置：默认后缀
    suffix = " 峭壁"

    Application.StartNewUndoEntry

    ' 遍历当前选中的幻灯片
    For Each sld In ActiveWindow.Selection.SlideRange

        ' 遍历幻灯片中的所有形状
        For Each shp In sld.Shapes

            ' 如果名称尚未包含后缀，则添加
            If Right$(shp.Name, Len(suffix)) <> suffix Then
                shp.Name = shp.Name & suffix
            End If

        Next shp

    Next sld

    Exit Sub
ErrHandler:
    MsgBox "执行失败（" & Err.Number & "）：" & Err.Description, vbExclamation, "错误"
End Sub
