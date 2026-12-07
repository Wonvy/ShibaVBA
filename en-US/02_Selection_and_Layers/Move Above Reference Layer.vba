'@id move-above-reference-layer
'@name Move Above Reference Layer
'@desc Move the selected layers directly above the last-selected reference shape in z-order.
'@author Xiaowan Briefing
'@icon mso:ObjectBringForward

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

Public Sub Run_bt_ShapePosition_Up()
    bt_ShapePosition "bt_ShapePosition_Up"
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAGHSURBVFhH7ZZLSwJRHEdHgj
'@thumb+ 5Iu+g79DFqURAt1Y005M1N71Qaa6JEXBqZ2EPBsRk3MxQiPVQqkV44OT5qoVhQbSKS26R3IYij0wy0uQd+2/M/u3sJTCvpA7OzIIDAPTfl17oCb91NH5rXZG1f094dg3y8BMs0hHdO7Suuw5IwU5W9/U19dwwSD7
'@thumb+ Jf2RX4cj6reZ+ZZVjgQU724gAcgANwwD8GCEBE7p7QPaDIkxm3221hmKNAKBTysywbsNvtJLrXhu4BOc6YzOfzLGwhEomcoHtt6B4gcqaUJEn76HYDhmGi6F4bOAAHGIoCuP39zbynFzSvfuOAjzHzpaqAhxiZeU
'@thumb+ vN15/jtm+lVRK2j7JgqTwp7PV0unodHGFFUdxBtxsoBRC+pdGB4Mb40B41Nqg016Jp8uw46k8mOF+npRLc9kWc26zValfodgPFgF5ZdW2RyKcaXQJomrYin2pwQFQGaf4ORVFzyKeacDjc8THqGaPROCw/sy6Px+
'@thumb+ NQM6/XSwEAJpAGI0MQP/7uoCZpaCr9AAAAAElFTkSuQmCC
