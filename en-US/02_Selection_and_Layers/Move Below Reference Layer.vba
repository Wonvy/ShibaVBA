'@id move-below-reference-layer
'@name Move Below Reference Layer
'@desc Move the selected layers directly below the last-selected reference shape in z-order.
'@author Xiaowan Briefing
'@icon mso:ObjectSendBackward

Option Explicit
Option Base 0

Private Type ShapeRect
    ID As Long
    subShape As String
    left As Double
    top As Double
    right As Double
    bottom As Double
End Type

Private g_ShapeRect As ShapeRect

Public Sub Run_bt_ShapePosition_Down()
    bt_ShapePosition "bt_ShapePosition_Down"
End Sub

Sub bt_ShapePosition(controlTag As String)
    On Error GoTo hexit
    Dim oSld As slide
    Dim oShp As shape
    Dim oShpNext As shape
    Dim oShp2 As shape
    Dim oShpID As Long
    Dim oDown As Boolean
    Dim oleft As Double, oTop As Double, owidth As Double, oheight As Double, oZOrder As Double
    
    Select Case controlTag
        Case "bt_ShapePosition_Up": oDown = True
        Case "bt_ShapePosition_Down": oDown = False
    End Select
    
    If ActiveWindow.Selection.Type < 2 Then Exit Sub
    
    If ActiveWindow.Selection.ShapeRange.count <> 1 Then
        If ActiveWindow.Selection.ShapeRange.count >= 2 Then
            LayoutMove oDown
        End If
        Exit Sub
    End If
    
    
    Set oSld = ActiveWindow.Selection.SlideRange(1)
    Set oShp = ActiveWindow.Selection.ShapeRange(1)
    With oShp
        oleft = .left
        oTop = .top
        owidth = .width
        oheight = .height
        oZOrder = .ZOrderPosition
        oShpID = .ID
    End With
    ActiveWindow.Selection.Unselect
    
    '判断数组是否有此ID
    'Debug.Print "<" & oShpID & ">"
    If InStr(1, g_ShapeRect.subShape, "<" & oShpID & ">") > 0 Then
        '有，取坐标，判断是否在顶层图形内
        If oShp.left >= g_ShapeRect.left And oShp.left + oShp.width <= g_ShapeRect.right And _
            oShp.top >= g_ShapeRect.top And oShp.top + oShp.height <= g_ShapeRect.bottom And oShp.Visible = msoTrue Then
            Set oShpNext = GetShapeByShapeID(oSld, GetShapeNextID(g_ShapeRect.subShape, oShp.ID, oDown))
            oShpNext.Select msoTrue
            Exit Sub
        Else
            GoTo ThisTop '重置
        End If
    Else
        GoTo ThisTop '重置
    End If
    Exit Sub
ThisTop:
    '重置'下层存入数组，本层坐标存数组
    g_ShapeRect.ID = oShp.ID
    g_ShapeRect.subShape = "<" & oShp.ID & ">" '区域内图层字符串
    g_ShapeRect.left = oShp.left
    g_ShapeRect.top = oShp.top
    g_ShapeRect.right = oShp.left + oShp.width
    g_ShapeRect.bottom = oShp.top + oShp.height
    For Each oShp2 In oSld.Shapes
        With oShp2
            If .left >= oleft And .left + .width <= oleft + owidth And _
                .top >= oTop And .top + .height <= oTop + oheight And .Visible = msoTrue And _
                .ZOrderPosition < oShp.ZOrderPosition Then
                g_ShapeRect.subShape = g_ShapeRect.subShape & "<" & .ID & ">"
                'Debug.Print .id
            End If
        End With
    Next
    
    '选择下一个图形
    Set oShpNext = GetShapeByShapeID(oSld, GetShapeNextID(g_ShapeRect.subShape, oShp.ID, True))
    oShpNext.Select msoTrue
    Exit Sub
hexit:     WriteLog "bt_ShapePosition", Err.Number, Err.Description
End Sub

Sub LayoutMove(oupdown As Boolean)
    On Error GoTo hexit
    Dim oSld As slide, oShpR As ShapeRange, oShp As shape, oShpL As shape
    Dim oZoder As Long, oCount As Long, i As Long
    
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then Exit Sub
    If ActiveWindow.Selection.ShapeRange.count < 2 Then Exit Sub
    
    Set oShpR = ActiveWindow.Selection.ShapeRange
    oCount = oShpR.count
    
    '添加标记
    oZoder = oShpR(oCount).ZOrderPosition
    For i = 1 To oCount - 1 Step 1
        oShpR(i).Tags.add ("zoder"), oShpR(i).ZOrderPosition
    Next
    Set oShpL = oShpR(oCount)
    If oupdown = True Then
        GoTo up
    Else
        GoTo down
    End If
    
    
    Exit Sub
up:     '移动到它上一层
    For i = 1 To oCount - 1 Step 1  '移动底部图层
        If oShpR(i).ZOrderPosition < oZoder Then
            While oShpR(i).ZOrderPosition < oShpL.ZOrderPosition
                oShpR(i).ZOrder msoBringForward
            Wend
            Set oShpL = oShpR(i)
        End If
    Next
    For i = 1 To oCount - 1 Step 1  '移动顶部图层
        If oShpR(i).ZOrderPosition > oZoder Then
            While oShpR(i).ZOrderPosition > oShpL.ZOrderPosition
                oShpR(i).ZOrder msoSendBackward
            Wend
            Set oShpL = oShpR(i)
        End If
    Next
    '删除标记
    For i = 1 To oCount - 1 Step 1
        oShpR(i).Tags.Delete "zoder"
    Next
    
down:     '移动到它上一层
    For i = 1 To oCount - 1 Step 1 '移动顶部图层
        If oShpR(i).ZOrderPosition > oZoder Then
            While oShpR(i).ZOrderPosition > oShpL.ZOrderPosition
                oShpR(i).ZOrder msoSendBackward
            Wend
            Set oShpL = oShpR(i)
        End If
    Next
    For i = 1 To oCount - 1 Step 1 '移动底部图层
        If oShpR(i).ZOrderPosition < oZoder Then
            While oShpR(i).ZOrderPosition < oShpL.ZOrderPosition
                oShpR(i).ZOrder msoBringForward
            Wend
            Set oShpL = oShpR(i)
        End If
    Next
    '删除标记
    For i = 1 To oCount - 1 Step 1
        oShpR(i).Tags.Delete "zoder"
    Next
    
    Exit Sub
hexit:     WriteLog "LayoutMove", Err.Number, Err.Description
End Sub

Function GetShapeByShapeID(oSld As slide, oID As Long) As shape
    On Error GoTo hexit
    Dim oShp As shape
    For Each oShp In oSld.Shapes
        'Debug.Print oShp.id & " : " & oID
        If oShp.ID = oID And oShp.Visible = msoTrue Then
            Set GetShapeByShapeID = oShp
            Exit Function
        End If
    Next oShp
    Set GetShapeByShapeID = Nothing
    Exit Function
hexit:     WriteLog "GetShapeByShapeID", Err.Number, Err.Description
End Function

Function GetShapeNextID(arrString As String, oThis As Long, oupdown As Boolean) As Long
    On Error GoTo hexit
    'arrString 所有图层字符串 “<1><4><7>……”形式
    'oupdown True 向上一层; False 向下一层
    'oThis 当前图层ID
    Dim tempArr As Variant
    Dim tempStr As String
    Dim ArrID As Long
    Dim i As Long
    tempArr = Split(arrString, "><")
    For i = LBound(tempArr) To UBound(tempArr) Step 1
        tempStr = Replace(tempArr(i), "<", "")
        tempStr = Replace(tempStr, ">", "")
        If val(oThis) = tempStr Then
            ArrID = i
            Exit For
        End If
    Next i
    If oupdown = True Then
        If ArrID + 1 > UBound(tempArr) Then
            ArrID = LBound(tempArr)
        Else
            ArrID = ArrID + 1
        End If
    Else
        If ArrID - 1 < LBound(tempArr) Then
            ArrID = UBound(tempArr)
        Else
            ArrID = ArrID - 1
        End If
    End If
    tempStr = Replace(tempArr(ArrID), "<", "")
    tempStr = Replace(tempStr, ">", "")
    'Debug.Print Val(tempStr)
    GetShapeNextID = val(tempStr)
    
    Exit Function
hexit:     WriteLog "GetShapeNextID", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAGxSURBVFhHYxgFyODM6uyOB3
'@thumb+ vLl93YVrSEUvxgT9nSM2uye4HGMkNMJwwYgZY/+v+4////6x2U44d9/x/trXgFNJcNYjxhwHh/T/nlX5db/789UUcx/nGx5f+DPeW3geaOOmDUAaMOGIYO+H6hGWwBPvz/dtf/x/srHgPNpZ4D3p2E0E/2l928uz
'@thumb+ 3r1N3t2adx4ef7C89cWJm0Fmo2UYCgAz6dafz/6kjlh8bylOpFS5avWrF8+arlOPCyZctWg+i1a9cugeGtW7cua2trK4bahwGIcsDLgyUvpvY3L/lPJti4ceMBqH0YgFgHvJw2oXHB339QE0kEmzZt2gy1DwOQ5I
'@thumb+ A/f6EmkghGHTC4HfBwb/k1UGsGZBE2/P1Cy/9Xh0reTu9vXEgTB9zcXnzx4+mGv08PVf7Bhl8drfnzaHfBsyl9DTQJAYYFzeFKKybEaK/sjtbEhpf1RWjNa/JW6e3troWaRzLA6wBiQX9/fwnUPJIBtRxQBjWPZD
'@thumb+ DqgM1AADWGfNDd3V0PNY9ksG7dOpyVEdEgMzPTbsqUKT3Tpk1rJwXPmDGju7y8PB5qzCgAAgYGAK8X4qMediXHAAAAAElFTkSuQmCC
