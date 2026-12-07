'@id group-by-proximity
'@name Group by Proximity
'@desc Automatically group nearby shapes on the current slide based on spatial proximity.
'@author Xiaowan Briefing
'@icon mso:ObjectsGroup

Option Explicit
Option Base 0

Private Type pRect
    left As Double
    top As Double
    width As Double
    height As Double
End Type

Sub bt_Group_Intimacy()
    On Error GoTo hexit
    Dim oSld As slide
    Dim oShp As shape, oShpSub As shape, oShpR As ShapeRange
    Dim oRect As pRect
    Dim oShpRect As Variant
    Dim ArrRect() As String
    Dim ArrRectPos() As String
    Dim strRect As String
    Dim i As Long
    Dim wucha As Long
    wucha = 5
    If ActiveWindow.Selection.Type < ppSelectionShapes Then Exit Sub
    Set oSld = ActiveWindow.Selection.SlideRange(1)
    Set oShpR = ActiveWindow.Selection.ShapeRange
    
    oShpRect = ArrGroupSizeByShpR(oShpR)
    oRect.left = Int(oShpRect(1))
    oRect.top = Int(oShpRect(2))
    oRect.width = Int(oShpRect(3))
    oRect.height = Int(oShpRect(4))

    For Each oShp In oSld.Shapes
        With oShp
            If Abs(.width - oRect.width) < wucha And Abs(.height - oRect.height) < wucha Then
                strRect = strRect & "|" & .left & "," & .top & "," & .width & "," & .height
            End If
        End With
    Next
    If Len(strRect) < 3 Then Exit Sub
    strRect = right(strRect, Len(strRect) - 1)
    ArrRect = Split(strRect, "|")

    For i = 0 To UBound(ArrRect) Step 1
        ActiveWindow.Selection.Unselect
        ArrRectPos = Split(ArrRect(i), ",")
        oRect.left = val(ArrRectPos(0))
        oRect.top = val(ArrRectPos(1))
        oRect.width = val(ArrRectPos(2))
        oRect.height = val(ArrRectPos(3))
        
        For Each oShp In oSld.Shapes
            If IsOnShape(oRect, oShp) = True Then
                oShp.Select msoFalse
            End If
        Next oShp
        
        If ActiveWindow.Selection.Type >= ppSelectionShapes Then
            With ActiveWindow.Selection.ShapeRange
                If .count > 1 Then .group.Tags.add "tempGroup", "1"
            End With
        End If

    Next
    
    ActiveWindow.Selection.Unselect
    For Each oShp In oSld.Shapes
        With oShp
            If .Tags("tempGroup") = "1" Then
                .Select msoFalse
                .Tags.Delete "tempGroup"
            End If
        End With
    Next
    'oSld.Shapes.Range(Array("166", "160", "155")).Group
    Exit Sub
hexit: WriteLog "bt_Group_Intimacy", Err.Number, Err.Description
End Sub

Function ArrGroupSizeByShpR(oShpR As ShapeRange)
    On Error GoTo hexit
    Dim oSld As slide
    Dim oShp As shape
    Dim oCount As Integer
    Dim x As Integer
    Dim L_left As Double
    Dim L_right As Double
    Dim L_top As Double
    Dim L_bottom As Double
    Dim pWidth As Double
    Dim pHeight As Double
    Dim oleft As Double
    Dim oTop As Double
    Dim owidth As Double
    Dim oheight As Double
    Dim Offset_x As Double
    Dim Offset_y As Double
    Dim oSize(5) As Double
    
    ' 幻灯片大小
    With ActivePresentation.PageSetup
        pWidth = .slideWidth
        pHeight = .slideHeight
    End With
    
    Set oSld = ActiveWindow.Selection.SlideRange(1)
    oCount = oShpR.count
    
    With oShpR(1)
        L_left = .left
        L_right = .left + .width
        L_top = .top
        L_bottom = .top + .height
        If oCount = 1 Then '单个元素
            oSize(1) = .left
            oSize(2) = .top
            oSize(3) = .width
            oSize(4) = .height
            ArrGroupSizeByShpR = oSize()
            Exit Function
        End If
    End With
    
    For x = 2 To oCount
        With oShpR(x)
            If .left < L_left Then L_left = .left
            If .left + .width > L_right Then L_right = .left + .width
            If .top < L_top Then L_top = .top
            If .top + .height > L_bottom Then L_bottom = .top + .height
        End With
    Next
    
    ' 整体大小
    oleft = L_left
    oTop = L_top
    owidth = L_right - L_left
    oheight = L_bottom - L_top
    oSize(0) = 1
    oSize(1) = oleft
    oSize(2) = oTop
    oSize(3) = owidth
    oSize(4) = oheight
    
    ArrGroupSizeByShpR = oSize()
    Exit Function
hexit:
    WriteLog "ArrGroupSizeByShpR"
End Function

Function IsOnShape(ByRef oRect As pRect, ByVal oShpSub As shape, Optional ByVal wucha As Long = 10) As Boolean
    On Error GoTo hexit
    Dim oSld As slide
    Dim oleft#, oTop#, owidth#, oheight#
    With oRect
        oleft = .left
        oTop = .top
        owidth = .width
        oheight = .height
    End With
    With oShpSub
        If .left >= oleft - wucha And .left + .width <= oleft + owidth + wucha And _
           .top >= oTop - wucha And .top + .height <= oTop + oheight + wucha Then
            IsOnShape = True
            Exit Function
        Else
            IsOnShape = False
            Exit Function
        End If
    End With
    Exit Function
hexit: WriteLog "IsOnShape", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAMUSURBVFhHYxgUwNDQkEUnqE
'@thumb+ LRMKReWcM+i1tISEhSSUlJWURERIkULCMjo6SqqqoYEhLCCjUaBej5x/EbRNaoaPnkyUKFIMAEaLlH5bpPfq17fxpEtUaeP318z+XLl39cuHDhOyn40qVL37ds2fLVxcVFA2o0CrDNnFoc1H30p2v5ymtALhtEFA
'@thumb+ jMga7ybd79P3TSxf9aEW1x//79PfKfTHDv3r3/1tbWWlCjUYB9zqyG2Dl3/3tUr3sL5LJDRIFAzTKRxyCqPdIwvi+GQcRc+evnT2eh5pEMrl279gfoAE2o0SjALLpe06V0eYxVxmRfIJcRIgoEMoKCUheBwf7v55
'@thumb+ dD375+Pvvr168fUPNIBvgcgBNIS0urADVCjaAMkOUAUOoFJSKoGRSBAXfAzZs3/+jo6ChCjSYOEHLA379//798+fL/06dP/z979gwnfv78+f+jR4/+MTU1dRMXF1cgupwg5ACQ5bt37wYF7/+rV6/ixNevX/+/d+
'@thumb+ /e//v27ftx8eLFbyAzkTHOcoKQA0A+v3HjBpSHHzx48OD/u3fvoDxMgLWcIOQAUPCCfEgMuH379v8nT55AeZgAayIddcCoA0YdAKyMlIEW/IaqwQDv378HFbFQHn5w//79/48fP4byMAFWB2hrayuBSihQOQ5SgI
'@thumb+ yBpdtvUPEKKuHu3r0L9iE+fPDgQXCI4QJYHQAqm0HFo6OjoxZIEhmbm5trAMt29/379/8AGQwKXnwYpObPnz9Q6zABVgcQASSAbUScaYQUQJYDCCVSUsCoA0DpxN7eXhtqNHGAGg74+vXry88f3q28cOLQPGBziR
'@thumb+ dqNATo+efz22dOL3YqWlgFajpDheGAUDlBDABavoqBQURZN3F6gU36lBSgsUwQ04HAOKRGLbDz8P8YYKfBKXtGMlQYDvCVE8RgYPnw9+LJw3PVIrvL4hY8/u9Zs/4z0FhEx8QotFzWHdhd8m3eec8utR/UaUAB+M
'@thumb+ oJYrCrq6u2oYaQhE36pBT/9v33XcuW7QUai9F/BAmAXIXosVAfMAMxBxBj7bwOAGBgAABCGWPs2gWKpgAAAABJRU5ErkJggg==
