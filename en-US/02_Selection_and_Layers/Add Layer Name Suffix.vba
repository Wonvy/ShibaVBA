'@id add-layer-name-suffix
'@name Add Layer Name Suffix
'@desc Append a specified suffix to the end of each layer name on the selected slides if not already present.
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
        MsgBox "Please select at least one slide first.", vbInformation, "Notice"
        Exit Sub
    End If

    ' 用户配置：默认后缀
    suffix = " Cliff"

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
    MsgBox "Execution failed (" & Err.Number & "）：" & Err.Description, vbExclamation, "Error"
End Sub
