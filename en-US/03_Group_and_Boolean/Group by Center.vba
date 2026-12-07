'@id group-by-center
'@name Group by Center
'@desc Group shapes whose centers align or fall within the same region on the slide.
'@author Xiaowan Briefing
'@icon mso:ObjectsGroup

Option Explicit
Option Base 0

Sub bt_GroupcCircle()
    On Error GoTo hexit
    Dim oSld As slide
    Dim oShp As shape
    Dim oCount As Integer
    Dim oLine As Double
    Dim Circle_center_x As Double
    Dim Circle_center_y As Double
    Dim Circle_width As Double
    Dim Circle_height As Double
    Dim pi As Double
    pi = 3.14159265358979
    
    If ActiveWindow.Selection.Type = ppSelectionNone Then Exit Sub
    If ActiveWindow.Selection.ShapeRange.count < 2 Then Exit Sub
    Set oSld = ActiveWindow.Selection.SlideRange(1)
    oCount = ActiveWindow.Selection.ShapeRange.count
    
    With ActiveWindow.Selection.ShapeRange(oCount)
        Circle_center_x = .left + .width / 2
        Circle_center_y = .top + .height / 2
    End With
    
    If ArrGroupSize()(0) = 0 Then Exit Sub
    
    Circle_width = ArrGroupSize()(3)
    Circle_height = ArrGroupSize()(4)
    If Circle_width > Circle_height Then
        Circle_height = Circle_width
    Else
        Circle_width = Circle_height
    End If
    
    ' 添加圆
    With oSld.Shapes.AddShape(msoShapeOval, _
            Circle_center_x - Circle_width / 2 * 2, _
            Circle_center_y - Circle_height / 2 * 2, _
            Circle_width * 2, _
            Circle_height * 2)
        .Fill.Visible = msoFalse
        .line.foreColor.RGB = RGB(255, 0, 0)
        .line.Visible = msoFalse
        .Select msoFalse
    End With
    
    With ActiveWindow.Selection.ShapeRange
        .group.Select
    End With
    Exit Sub
hexit:     WriteLog "bt_GroupcCircle", Err.Number, Err.Description
End Sub

Function ArrGroupSize()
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
    
    
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then
        ArrGroupSize = oSize()
        Exit Function
    End If
    
    ' 幻灯片大小
    With ActivePresentation.PageSetup
        pWidth = .slideWidth
        pHeight = .slideHeight
    End With
    
    Set oSld = ActiveWindow.Selection.SlideRange(1)
    oCount = ActiveWindow.Selection.ShapeRange.count
    
    ' 单个元素
    If oCount = 1 Then
        Exit Function
    End If
    
    With ActiveWindow.Selection.ShapeRange(1)
        L_left = .left
        L_right = .left + .width
        L_top = .top
        L_bottom = .top + .height
    End With
    
    For x = 2 To oCount
        With ActiveWindow.Selection.ShapeRange(x)
            If .left < L_left Then L_left = .left
            If .left + .width > L_right Then L_right = .left + .width
            If .top < L_top Then L_top = .top
            If .top + .height > L_bottom Then L_bottom = .top + .height
        End With
    Next
    
    '    Debug.Print "左: " & ConvertPointToCm(L_left) & " 厘米"
    '    Debug.Print "右: " & ConvertPointToCm(L_right) & " 厘米"
    '    Debug.Print "上: " & ConvertPointToCm(L_top) & " 厘米"
    '    Debug.Print "下: " & ConvertPointToCm(L_bottom) & " 厘米"
    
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
    
    ArrGroupSize = oSize()
    '    Debug.Print "整体-宽" & ConvertPointToCm(oWidth) & " 厘米"
    '    Debug.Print "整体-高" & ConvertPointToCm(oHeight) & " 厘米"
hexit:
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
