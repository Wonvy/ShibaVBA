'@id split-chinese-radicals
'@name Split Chinese Radicals
'@desc Split Chinese characters in selected text into separate radical vector shapes.
'@author Xiaowan Briefing
'@icon mso:ObjectEditText

Option Explicit
Option Base 0

Sub bt_TextRadical()
    On Error GoTo hexit
    Dim oShp As shape
    Dim oShp1 As shape
    Dim oShp2 As shape
    Dim oShpR As ShapeRange
    Dim oSld As slide
    Dim i As Long, oCount As Long
    If ActiveWindow.Selection.Type < 2 Then Exit Sub
    Set oShp1 = ActiveWindow.Selection.ShapeRange(1)
    
    Set oSld = ActiveWindow.Selection.SlideRange(1)
    Set oShp2 = oSld.Shapes.AddShape(msoShapeRectangle, -10, -10, 10, 10)
    
    oShp1.name = "w" & oShp1.ID
    oShp2.name = "w" & oShp2.ID
    
    Set oShpR = oSld.Shapes.Range(Array(oShp1.name, oShp2.name))
    oShpR.MergeShapes (msoMergeFragment), oShp1
    oShpR.Select
    
    If MsgBox("Yes = Auto-delete font fragments (works for ~90% of characters); No = Keep them to adjust manually", vbYesNo) = vbYes Then
        '删除内部图形
        oCount = ActiveWindow.Selection.ShapeRange.count
        For i = oCount To 1 Step -1
            Set oShp = ActiveWindow.Selection.ShapeRange(i)
            'Debug.Print "名称 " & ActiveWindow.Selection.ShapeRange(i).Name
            'Debug.Print "顶点数量" & getShapeNodeCount(ActiveWindow.Selection.ShapeRange(i))
            If getShapeNodeCount(oShp) >= 3 And getShapeNodeCount(oShp) <= 5 Then
                '  Debug.Print ActiveWindow.Selection.ShapeRange(i).Name
                '   Debug.Print "顶点数量" & getShapeNodeCount(ActiveWindow.Selection.ShapeRange(i))
                If ShaR_hasShape(oShp, ActiveWindow.Selection.ShapeRange) = True Then
                    ActiveWindow.Selection.ShapeRange(i).Delete
                End If
            End If
        Next
    Else
        
    End If
    Exit Sub
hexit:     WriteLog "bt_TextRadical", Err.Number, Err.Description
End Sub

Private Function getShapeNodeCount(oShp As shape) As Long '获取顶点数量 不含锚点
    On Error GoTo hexit
    Dim oSld As slide
    Dim oNode As ShapeNode
    Dim i As Integer
    Dim currXvalue As Double
    Dim currYvalue As Double
    Dim oNodeType As Integer
    Dim pointline As Boolean
    Dim oPointCount As Long
    oNodeType = 0
    oPointCount = 0
    
    Set oSld = ActiveWindow.Selection.SlideRange(1)
    
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then Exit Function
    If oShp.Type <> 5 Then Exit Function
    
    With oShp
        oShp.name = oShp.ID
        For i = 1 To .Nodes.count
            Set oNode = .Nodes(i)
            With oNode
                currXvalue = .Points(1, 1)
                currYvalue = .Points(1, 2)
                If .SegmentType = msoSegmentLine Then
                    oPointCount = oPointCount + 1 '顶点
                    pointline = True
                    oNodeType = -1
                Else
                    If i = oNodeType Then
                        oPointCount = oPointCount + 1 '顶点
                        oNodeType = i + 3
                    Else
                        If i = 1 Then
                            oNodeType = 4
                            oPointCount = oPointCount + 1 '顶点
                        Else
                            If pointline = True Then
                                'itemAdd_nodes i, oNode, "控制点"
                                oNodeType = i + 2
                            Else
                                'itemAdd_nodes i, oNode, "控制点"
                            End If
                        End If
                    End If
                    pointline = False
                End If
                
            End With
        Next
    End With
    getShapeNodeCount = oPointCount
    Exit Function
hexit:
    getShapeNodeCount = 0
End Function

Function ShaR_hasShape(oShpS As shape, oShpR As ShapeRange) As Boolean
    On Error GoTo hexit
    Dim oShp As shape
    For Each oShp In oShpR
        If oShpS.ID <> oShp.ID Then
            If oShpS.left > oShp.left And oShpS.left + oShpS.width < oShp.left + oShp.width And _
                oShpS.top > oShp.top And oShpS.top + oShpS.height < oShp.top + oShp.height Then
                ShaR_hasShape = True
                Exit Function
            End If
        End If
    Next
hexit:
    ShaR_hasShape = False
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAIXSURBVFhH7ZbNaxNBGMYDgt
'@thumb+ 4l3nLa3nPK3yAePHiXijc9ehC8WA2UIC2mEAiJAakHC4KaJqCWCm2xhbKBbehiiGJjBLWVZPOxzW6SzcrGx5nNpIuhHyO6oYf9wcMw887s+77PssP6PE4NwWDwgiAIE36/X3BLgUCApBAmQqHQeZbWIZlMPikWiz
'@thumb+ 1Zlg03VSgUepFIZJqldchms88wJlKp1AxL65BOpxdY/IBWx0SjZbCZg2VZUBQF1WqVW5VKBe122z6fSCQesLQOowVY/V+4My/iWnQVyn6XrQ7o9/vQdR2aptkjj+he0zTt81wFbJdruD63hklSwOLmF7Y6gDrQaD
'@thumb+ RQr9e5VavV0O0OGuEqILooI/6qgBcbn3ErtclWB7jugNru2d3v7KrQuyauzq7g03eVRcfgwKq8i8vhJWJ9GctbX3FlehmP335g0TE4cH9BIu9+DffIOPVUwo34Bm7G19H7adlxVx0o/djHpak32NpR7M2Ub4qOi3
'@thumb+ df4937PXvuqgPixwpmX27DZN0OebRUPPgaaAGufwUnMexqtNOjxO2AprVQJbfW6E1Gb77h7UfHw7o8TtwOGIbxV53xitsBuplWe1gX/yLPAc8BzwFuBzqdDprNJlRV/a+iz6TuHllAJpN5bkfHAPkDf8jSOsRisW
'@thumb+ g+ny+LolhyS7lcriRJUjkcDt9maf/gDNE5orMui+aguTxOAz7fb7imrdNla3PyAAAAAElFTkSuQmCC
