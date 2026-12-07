'@id show-group-center
'@name Show Group Center
'@desc Marks the combined center point of multiple selected shapes with a small red circle.
'@author Xiaowan Briefing
'@icon mso:ShapeDonut

Option Explicit
Option Base 0

Sub bt_Show_GroupCenter()
    On Error GoTo hexit
    Dim oSld As slide
    Dim oShp As shape
    Dim oLine As Double
    Dim Circle_center_x As Double
    Dim Circle_center_y As Double
    Dim pi As Double
    pi = 3.14159265358979
    
    If ActiveWindow.Selection.Type = ppSelectionNone Then Exit Sub
    If ActiveWindow.Selection.ShapeRange.count < 2 Then Exit Sub
    Set oSld = ActiveWindow.Selection.SlideRange(1)
    
    If ArrGroupSize()(0) = 1 Then
        With oSld.Shapes.AddShape(msoShapeOval, _
                ArrGroupSize()(1) + ArrGroupSize()(3) / 2 - 5, _
                ArrGroupSize()(2) + ArrGroupSize()(4) / 2 - 5, _
                10, 10)
            .Fill.Solid
            .Fill.foreColor.RGB = RGB(255, 0, 0)
            .line.Visible = msoFalse
        End With
    End If
    Exit Sub
hexit:     WriteLog "bt_Show_GroupCenter", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAUNSURBVFhH7ZdpLKVnFMd1Zh
'@thumb+ qdD1OJL9qKzogtRKKNWmqGWmoJE6QIEaXEFvtSO9Pa2pTYh1iGIEQwtqKdMtROfKiliBH7RWxDiFiu5el5vCfu5V7j3s58adLfF4n7f87zvM97zv+cV+S/iJiMjIySnJycFvzVUVRU1FZSUlKTkpJ6AL/dYiTvnl
'@thumb+ sGBgZf+fj4/BwbG/siNzd3sbi4+KS6uppUVFSQoqKivczMzNGwsLByFxcXHzzMu0FHR+dRUFBQZUlJyevR0VGytbVFjo6OCDenp6dkf3+frKyskLa2NpKamjrl5OT0g7i4+EcY5l9x293d/Xt42s3p6WncSjDoYT
'@thumb+ o7O0l8fHyvpaXlQ4wnFPf8/f1zGhsbCZvNxrDCs7S0RLKzs1m2trbWGFcg7vr5+T3r7e3FMG/H3t4eKSgo2PoGwPhvxtXVNaKpqQmXX4a+64WFBdLc3EyDzqelpb3Kysp6VVpa+npwcPA8P/hB/5+SkrJgbGz8OW
'@thumb+ 7Dn4dAXl7eJr9r39jYIJCIhwEBAc/hvbppamqqKSsrK6ioqCjq6uoa2dvbP4EKGerq6iLHx8e4isPMzAwJCQmpgW1Emd14uQOCqsXFRVzCYW5ujiQlJc2YmpragO59Rs6LqKjoJ5C4KZWVlezDw0NczaGhoeHIzM
'@thumb+ zMFuWX0dPT04ar3EbtBfTJk5OTp4yMjNRQeiPgBVG1tbXwxk4xCsPa2hqJior6FSR3GSUXvr6+P01MTKCU4eTkhJSXl++bmJhYoUxQbkO88vHxcYzEcHZ2RsrKyna0tLRUUXfBh1Czv+/s7KCUYX5+ngQGBj6H36
'@thumb+ +99uvQ0NBQz8/P37h6C9QfHBwcvFDGQL0dxKyryQfVcGJhYeGCMmF5D6z5NxaLhdEYaDKCsxaihkFeXv5LuGqe1IWKYIEVf4EyoXF0dPxxYGAAozHQkoyMjHyBEgZZWVntmpoalHCAOp+ArieNMqEB7/Fsb2/HaA
'@thumb+ zUpmNiYjpQwgCbPKKd7SoZGRmTCgoKcigTGhsbG1/6zrmhzggHaEcJA+3nUIJ7NEu5AePZ1tfX/xplQuPp6fl0ZGQEozGsr6+TiIiIepQwSEhIPKD9/ODgAGUMfX19NGOfoExYxMAZh6/aM23p3t7ev6DmgjuQGG
'@thumb+ XUKLihixMSEkbg948ZmeCYm5t/V1dXd3lwAKCPnPJtTJCx3h0dHZeLFuju7iZubm7JKBMI8ACZxMTEvzc3NzEKAx1koD3PQNXdRymH+0B6evrkVS+gjQW8/cjZ2TkaZDcakqqqqjzc5suxsTGMwIE6I/SKNJTyAm
'@thumb+ NUdE9PD8o50NyA6yQwE5apq6trgJTf8CkG1/4tfXJ+m9MHycnJYcEBP0M9L3SGg8TpW15exmWXoRkNI9oadTg4bIyVlVUATDuBHh4eGXFxcX9VVVWxafPiR0tLC4FbjMStrgeeQheGjLXd3V1cygu11/7+fkJNht
'@thumb+ b58PAwudpHuKEHDw4OrpeWlr6H27wZa2trWzpGbW/zdGehoWUHxvMSvh8+xfCCAZXymI5cs7OzGEo4aDK3traS0NDQSmh2khhWOAwNDVUgQA0MF+zV1dXzfn4T1OtptkOusPCd8w4fQiIKY5R9eHh4bWFh4Sb98J
'@thumb+ iamjqfbqiv03dPx++hoSFSX19/DLc2SUtNTU2NZ+h4Wz6QlJRUtrOzc4XB9CnUei2MV39GR0f/QT/JvLy84qFvPAadFCP/H0EQEfkHMU0Z8LSYSb8AAAAASUVORK5CYII=
