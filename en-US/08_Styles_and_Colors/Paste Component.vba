'@id paste-component
'@name Paste Component
'@desc Select the original component, copy the new component, and automatically replace text while preserving alignment. [Steps] 1. Select the original component to replace (a group or multiple shapes). 2. Copy the new component to the clipboard. 3. Click this button to perform the replacement. [Features] • Smart text shape detection • Natural reading order sorting • Automatic center alignment • Batch processing support
'@author Xiaowan Briefing
'@icon mso:FormatPainter

Option Explicit
Option Base 0

Sub ReplaceComponentTexts()
    On Error GoTo hexit
    Dim sel As Selection
    Set sel = ActiveWindow.Selection
    If sel.Type <> ppSelectionShapes Or sel.ShapeRange.count = 0 Then
        MsgBox "Please select the original component (a group or multiple shapes) first!"
        Exit Sub
    End If

    Dim shp As shape
    Dim shapeList() As shape
    Dim shapeCount As Long
    Dim i As Long, k As Long
    shapeCount = 0
    ' 先将所有Shape存入数组，便于后续倒序处理
    For Each shp In sel.ShapeRange
        shapeCount = shapeCount + 1
        ReDim Preserve shapeList(1 To shapeCount)
        Set shapeList(shapeCount) = shp
    Next shp

    ' 1. 逐个处理每个原组件（按选择顺序）
    For i = 1 To shapeCount
        ' 2. 收集当前原组件的文本并按视觉顺序排序
        Dim currentOrigArr As Variant, currentOrigIdx As Long
        Dim currentCenterSumX As Double, currentCenterSumY As Double
        currentOrigIdx = 0
        currentOrigArr = Empty
        currentCenterSumX = 0: currentCenterSumY = 0
        TagAndCollectTextsWithIdSortedAndSort shapeList(i), currentOrigArr, currentOrigIdx, currentCenterSumX, currentCenterSumY
        If currentOrigIdx = 0 Then
            ' 如果当前组件没有文本，跳过
            GoTo NextComponent
        End If
        
        ' 调试：显示收集并排序后的位置信息
        Dim debugInfo As String
        debugInfo = "Original component text (sorted by visual order):" & vbCrLf
        For k = 1 To currentOrigIdx
            debugInfo = debugInfo & k & ". " & currentOrigArr(1, k) & " (Top:" & currentOrigArr(4, k) & ", Left:" & currentOrigArr(5, k) & ")" & vbCrLf
        Next k
        Debug.Print "Original Component Text Order"
        Debug.Print debugInfo

        ' 3. 粘贴一次新组件到原组件左上角位置
        Dim pasteLeft As Double, pasteTop As Double
        pasteLeft = shapeList(i).left
        pasteTop = shapeList(i).top
        sel.SlideRange(1).Shapes.Paste.Select

        ' 6. 获取新组件文本并按视觉顺序排序
        Set sel = ActiveWindow.Selection
        If sel.Type <> ppSelectionShapes Or sel.ShapeRange.count = 0 Then
            MsgBox "Please select the new component first!"
            Exit Sub
        End If
        Dim newArr As Variant, newIdx As Long
        Dim newCenterSumX As Double, newCenterSumY As Double
        newIdx = 0
        newArr = Empty
        newCenterSumX = 0: newCenterSumY = 0
        Dim shpNew As shape
        For Each shpNew In sel.ShapeRange
            TagAndCollectTextsWithIdSortedAndSort shpNew, newArr, newIdx, newCenterSumX, newCenterSumY
        Next shpNew
        If newIdx = 0 Then
            MsgBox "Could not retrieve text from the new component!"
            Exit Sub
        End If
        
        ' 7. 移动新组件到原组件左上角位置
        Dim dx As Double, dy As Double
        dx = pasteLeft - sel.ShapeRange(1).left
        dy = pasteTop - sel.ShapeRange(1).top
        For Each shpNew In sel.ShapeRange
            shpNew.left = shpNew.left + dx
            shpNew.top = shpNew.top + dy
        Next shpNew

        ' 8. 调试信息：显示文本排序结果
        Dim debugMsg As String
        debugMsg = "Original component text order (by visual order):" & vbCrLf
        For k = 1 To currentOrigIdx
            debugMsg = debugMsg & k & ". " & currentOrigArr(1, k) & vbCrLf
        Next k
        debugMsg = debugMsg & vbCrLf & "New component text order (by visual order):" & vbCrLf
        For k = 1 To newIdx
            debugMsg = debugMsg & k & ". " & newArr(1, k) & vbCrLf
        Next k
        debugMsg = debugMsg & vbCrLf & "Items will be replaced one-to-one in this order"
        'MsgBox debugMsg, vbInformation, "文本排序调试"
        Debug.Print "Items will be replaced one-to-one in this order"
        Debug.Print debugInfo

        ' 9. 按视觉顺序一一对应替换文本
        Dim minCount As Long
        minCount = IIf(currentOrigIdx < newIdx, currentOrigIdx, newIdx)
        For k = 1 To minCount
            ' 直接按排序后的索引一一对应替换
            sel.SlideRange.Shapes(newArr(2, k)).TextFrame.TextRange.Text = currentOrigArr(1, k)
        Next k

        ' 9. 删除原组件（倒序删除避免索引错乱）
        If i = shapeCount Then
            ' 最后一个，直接删除
            shapeList(i).Delete
        Else
            ' 不是最后一个，标记删除（在循环结束后统一删除）
            shapeList(i).Tags.add "ToDelete", "1"
        End If
        
NextComponent:
    Next i

    ' 9. 删除所有标记的原组件
    Dim slideObj As slide
    Set slideObj = sel.SlideRange(1)
    For Each shp In slideObj.Shapes
        If shp.Tags("ToDelete") = "1" Then
            shp.Delete
        End If
    Next shp

    'MsgBox "全部替换并对齐完成，原组件已删除！"
    Exit Sub
hexit:         WriteLog "ReplaceComponentTexts", Err.Number, Err.Description
End Sub

Sub TagAndCollectTextsWithIdSortedAndSort(shp As shape, ByRef arr As Variant, ByRef idx As Long, ByRef centerSumX As Double, ByRef centerSumY As Double)
    On Error GoTo hexit
    ' 先收集所有文本
    TagAndCollectTextsWithIdSorted shp, arr, idx, centerSumX, centerSumY
    
    ' 收集完成后立即按视觉顺序排序
    If idx > 0 Then
        Call SortTextArrByRowAndCol(arr, idx)
    End If
    Exit Sub
hexit: WriteLog "TagAndCollectTextsWithIdSortedAndSort", Err.Number, Err.Description
End Sub

Sub TagAndCollectTextsWithIdSorted(shp As shape, ByRef arr As Variant, ByRef idx As Long, ByRef centerSumX As Double, ByRef centerSumY As Double)
    On Error GoTo hexit
    Dim i As Long
    If shp.Type = msoGroup Then
        For i = 1 To shp.GroupItems.count
            TagAndCollectTextsWithIdSorted shp.GroupItems(i), arr, idx, centerSumX, centerSumY
        Next i
    Else
        If HasShapeText(shp) Then
            idx = idx + 1
            If idx = 1 Then
                ReDim arr(1 To 7, 1 To 1)
            Else
                ReDim Preserve arr(1 To 7, 1 To idx)
            End If
            arr(1, idx) = shp.TextFrame.TextRange.Text
            arr(2, idx) = shp.name
            arr(3, idx) = shp.ID
            arr(4, idx) = shp.top
            arr(5, idx) = shp.left
            arr(6, idx) = shp.left + shp.width / 2
            arr(7, idx) = shp.top + shp.height / 2
            centerSumX = centerSumX + arr(6, idx)
            centerSumY = centerSumY + arr(7, idx)
        End If
    End If
    Exit Sub
hexit: WriteLog "TagAndCollectTextsWithIdSorted", Err.Number, Err.Description
End Sub

Sub SortTextArrByRowAndCol(ByRef arr As Variant, ByVal count As Long)
    On Error GoTo hexit
    Dim i As Long, j As Long
    Dim tmp(1 To 7) As Variant
    
    ' 简单的冒泡排序：按Top坐标排序，Top相同时按Left排序
    For i = 1 To count - 1
        For j = i + 1 To count
            ' 如果第i个的Top大于第j个的Top，或者Top相等但Left更大，则交换
            If arr(4, i) > arr(4, j) Or (arr(4, i) = arr(4, j) And arr(5, i) > arr(5, j)) Then
                ' 交换所有数据
                Dim m As Long
                For m = 1 To 7
                    tmp(m) = arr(m, i)
                    arr(m, i) = arr(m, j)
                    arr(m, j) = tmp(m)
                Next m
            End If
        Next j
    Next i
    Exit Sub
hexit: WriteLog "SortTextArrByRowAndCol", Err.Number, Err.Description
End Sub

Function HasShapeText(shp As shape) As Boolean
    On Error Resume Next
    HasShapeText = False
    If shp.HasTextFrame Then
        If shp.TextFrame.HasText Then
            If Len(Trim(shp.TextFrame.TextRange.Text)) > 0 Then
                HasShapeText = True
            End If
        End If
    End If
    Exit Function
End Function

Private Sub WriteLog(ByVal errName As String, Optional ByVal ErrNumber As Long = 0, Optional ByVal ErrDescription As String = "")
    If ErrNumber = 0 And Err.Number <> 0 Then
        ErrNumber = Err.Number
        If ErrDescription = "" Then ErrDescription = Err.Description
    End If
    If ErrNumber <> 0 Then
        Debug.Print "[ShibaVBA] " & errName & " (" & ErrNumber & "): " & ErrDescription
    End If
End Sub

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAOJSURBVFhH7ZVbSBRhFMelfD
'@thumb+ AIggjqycdeIkqI6GXxIYheQnQreoukBV3DrV13dmd3bnubbS9aUlFB0IUuSj5UPpimybqamtfEtNLUCst01Vwvee3rnO0zFprKSwqBPzjMzDffnP855zvfNzFrrLEa6HS6XRzHHddoNNvo0OoB4kdFURz0+/0Erq
'@thumb+ 8zMzN30lcrj8ViYex2O5FlmUiSRDAIGCtRqVTr6ZTlkZqaGm+1Wm9BeYszMjIO0OEYtVodZzKZrrrdbuJwOCLiaPgMc4fg/RY6denodCaVKAgdPp8vkhkIjOj1+t1arXarIAhPPB4PweznxZ1OZyQAqIA3OTl5HX
'@thumb+ WzNAaChkSvS7ji8fqJzWb7mR2scRNUxIUljxanz7MMwxioi6XRWHBq/6eg5fF0i4N8CHAXs0xCgQzC80IYBGRfAXYXM8bgcAyuA5B5CnWzOPyn1XHthfpDvRVs4VCtODfbKpPRRjsZb5S+thZxHGMRg9FBoDAEkA
'@thumb+ dWlJ2djWNt6enpe6i730MIvQGui0mbavO0qp4yk2PgGd80DoKzL2UyUieRwRqBhMDGm+xksln8HMjnslir7Q3UPRIAlh7LzfP8HVgSH/REPHX7Z/L96riuUqP/YwVb2Re0doWqeTLXJpPJF04y/FyMCEdbqFogky
'@thumb+ 1OMt4gtF+/xBstnD2E2WMQ2Plg00aj8TB1vzBeFRmOoOC3djf5QrP9m820ujCI8vNeThBE+9R882EwcB+G7ZhI3S+MD+Xsya/NDhKutykKKtnsSxcZrefyOZ7PtTtckeaD8hPcirDvaxISEmKp+4XRU8rIc7DmSq
'@thumb+ VXMpw3BTujL8jlMix/zyX/aEo8I6AXFh8A8q7MdJe0nyVDCoJKhg060SRNd5dzEsNKT3NyzmElusxm8z7qcnFUPjixsb+KC35rcysKKtkY7JaJRmkocJ/3mVnhRlpa2nbqbmlU3U6Nh23YgY2GXa8kGm24FKTTR/
'@thumb+ qrLJepi+Xz9JZm73CtOIyN+bsg8FwYqZcI9k1fpfXaw6uaDfTzf8PbJ1kp4QZpZrTh152BQeE4ngmdxQYv/eTf86pIf2YKRKLPBxTHUxKto8TI0qkrR2+F5QI2JfwTIuITkfNCmuksYdLolJXlikYT2xtgH2EQWP
'@thumb+ JwnW3sfZn5GH29OtyUkzZ/rrS2jtTbwt2lzEE6vLq0FRt2BG5rVfRxjTX+Z2JivgMSGTdEEGbLZQAAAABJRU5ErkJggg==
