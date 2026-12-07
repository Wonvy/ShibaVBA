'@id ungroup-all-on-slide
'@name Ungroup All Shapes on Slide
'@desc Recursively ungroup all grouped shapes on the current slide.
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
    MsgBox "Execution failed (" & Err.Number & "）：" & Err.Description, vbExclamation, "Error"
End Sub
