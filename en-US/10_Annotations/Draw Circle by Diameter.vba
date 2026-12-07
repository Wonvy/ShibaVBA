'@id draw-circle-by-diameter
'@name Draw Circle by Diameter
'@desc Draws a circle using the selected line or connector as its diameter and marks the center point.
'@author Xiaowan Briefing
'@icon mso:ShapeDonut

Option Explicit
Option Base 0

Sub bt_DrawCircle_Diamete()
    On Error GoTo hexit
    Dim oSld As slide
    Dim oShp As shape
    Dim oLine As Double
    Dim oAngle As Double
    Dim Circle_center_x As Double
    Dim Circle_center_y As Double
    Dim pi As Double
    pi = 3.14159265358979
    
    If ActiveWindow.Selection.Type = ppSelectionNone Then Exit Sub
    If ActiveWindow.Selection.ShapeRange.count < 1 Then Exit Sub
    Set oSld = ActiveWindow.Selection.SlideRange(1)
    
    For Each oShp In ActiveWindow.Selection.ShapeRange
        If oShp.Type = 9 Or oShp.AutoShapeType = -2 Then
            With oShp
                
                ' 添加圆心
                Circle_center_x = .left + .width / 2
                Circle_center_y = .top + .height / 2
                With oSld.Shapes.AddShape(msoShapeOval, Circle_center_x - 3, Circle_center_y - 3, 6, 6)
                    .Fill.foreColor.RGB = RGB(255, 0, 0)
                    .line.Visible = msoFalse
                End With
                
                ' 计算斜边
                oLine = dist(.left, .top + .height, .left + .width, .top)
                
                ' 添加圆周
                With oSld.Shapes.AddShape(msoShapeOval, Circle_center_x - oLine / 2, Circle_center_y - oLine / 2, oLine, oLine)
                    '                        .Line.DashStyle = msoLineDashDotDot
                    .line.Visible = msoTrue
                    .line.foreColor.RGB = RGB(255, 0, 0)
                    .Fill.Visible = msoFalse
                End With
                
            End With
        End If
    Next
    Exit Sub
hexit:     WriteLog "bt_DrawCircle_Diamete", Err.Number, Err.Description
End Sub

Function dist(x1, y1, x2, y2)
    dist = Sqr((x2 - x1) ^ 2 + (y2 - y1) ^ 2)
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
