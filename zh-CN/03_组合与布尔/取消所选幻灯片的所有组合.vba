'@id ungroup-all-on-slide
'@name 取消所选幻灯片的所有组合
'@desc 递归取消当前幻灯片上的所有形状组合
'@author ShibaVBA
'@icon mso:ObjectsUngroup

Option Explicit

Public Sub UnGroupAllShapesInSlide()
    On Error GoTo ErrHandler

    Dim sld As Slide
    Dim shp As Shape
    Dim i As Long
    Dim hasGroup As Boolean

    If Application.Presentations.Count = 0 Or ActiveWindow Is Nothing Then Exit Sub

    ' 获取当前活动幻灯片
    Set sld = ActiveWindow.View.Slide
    If sld Is Nothing Then Exit Sub

    Application.StartNewUndoEntry

    ' 持续检查，直到没有组合形状
    Do
        hasGroup = False

        ' 从后往前遍历，避免集合变化导致跳过
        For i = sld.Shapes.Count To 1 Step -1
            Set shp = sld.Shapes(i)

            If shp.Type = msoGroup Then
                shp.Ungroup
                hasGroup = True
            End If
        Next i

    Loop While hasGroup

    ' 清理对象
    Set shp = Nothing
    Set sld = Nothing
    Exit Sub
ErrHandler:
    MsgBox "执行失败（" & Err.Number & "）：" & Err.Description, vbExclamation, "错误"
End Sub
