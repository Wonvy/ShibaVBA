'@id incremental-size
'@name Incremental Size
'@desc [Click] Progressively increment both width and height of selected shapes in order. [Shift+Click] Increment width only. [Ctrl+Click] Increment height only.
'@author Xiaowan Briefing
'@icon mso:ShapesMoreShapes

Option Explicit
Option Base 0

#If VBA7 Then
    Private Declare PtrSafe Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
#Else
    Private Declare Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
#End If

Private Const VK_SHIFT As Long = &H10
Private Const VK_CONTROL As Long = &H11
Private Const VK_MENU As Long = &H12

Sub bt_ShapeSizeIncrement()
    On Error GoTo hexit
    Dim shp As shape
    Dim selectedShapes As ShapeRange
    Dim firstShape As shape
    Dim lastShape As shape
    Dim firstWidth As Double
    Dim lastWidth As Double
    Dim firstHeight As Double
    Dim lastHeight As Double
    Dim totalWidth As Double
    Dim totalHeight As Double
    Dim i As Long
    
    ' 检查是否至少选择了三个形状
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then
        MsgBox "Please select at least three shapes first!", vbExclamation
        Exit Sub
    End If
    
    Set selectedShapes = ActiveWindow.Selection.ShapeRange
    
    If selectedShapes.count < 3 Then
        MsgBox "Please select at least three shapes!", vbExclamation
        Exit Sub
    End If
    
    ' 获取第一个和最后一个形状
    Set firstShape = selectedShapes(1)
    Set lastShape = selectedShapes(selectedShapes.count)
    
    ' 获取第一个和最后一个形状的宽度和高度
    firstWidth = firstShape.width
    lastWidth = lastShape.width
    firstHeight = firstShape.height
    lastHeight = lastShape.height
    
    ' 计算宽度和高度的等分值
    totalWidth = lastWidth - firstWidth
    totalHeight = lastHeight - firstHeight
    
    ' 递进高度
    If isCtrlPressed Then
        For i = 2 To selectedShapes.count - 1
            Set shp = selectedShapes(i)
            shp.height = firstHeight + totalHeight * (i - 1) / (selectedShapes.count - 1)
        Next i
        Exit Sub
    End If
    
    ' 递进宽度
    If isShiftPressed Then
        ' 修改中间的形状
        For i = 2 To selectedShapes.count - 1
            Set shp = selectedShapes(i)
            shp.width = firstWidth + totalWidth * (i - 1) / (selectedShapes.count - 1)
        Next i
        Exit Sub
    End If
    
    ' 修改中间的形状
    For i = 2 To selectedShapes.count - 1
        Set shp = selectedShapes(i)
        
        ' 计算中间形状的宽度和高度
        shp.width = firstWidth + totalWidth * (i - 1) / (selectedShapes.count - 1)
        shp.height = firstHeight + totalHeight * (i - 1) / (selectedShapes.count - 1)
    Next i
    
    Exit Sub
hexit: WriteLog "bt_ShapeSizeIncrement", Err.Number, Err.Description
End Sub

Private Function isShiftPressed() As Boolean
    isShiftPressed = ((GetKeyState(VK_SHIFT) And &H8000) <> 0)
End Function

Private Function isCtrlPressed() As Boolean
    isCtrlPressed = ((GetKeyState(VK_CONTROL) And &H8000) <> 0)
End Function

Private Function IsAltPressed() As Boolean
    IsAltPressed = ((GetKeyState(VK_MENU) And &H8000) <> 0)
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAOfSURBVFhH1ZV7SFNRHMcX0R
'@thumb+ /Wn/5hFEL914ssMvojMexpadELH9kDilITsVyaD9KgrGlkaPMxNE1dma3Z7nSGm5oJNW8K29SZW5jT2qb21mhX593tbPtdxJx7+Yg+cODe8/p8zzn3wZgHFkFZODz2390QnVOflM1vE5bWyRQPX8i68rD25uQHLV
'@thumb+ nbIkt2Q7e5Z/Upjvd1Ll7cqNCSE9R0SFTw91+pO3zZC6/gW74wbM5YFseWFCl7P6mNhlEZaSQ0Vq1tMLz/x96kZyEwdipHmXnBBcL2xwUCKTev2onCf81l18iri2plokJ+Cy+lUPTkdn4ly2QyjYPPJg0KHeEXW7
'@thumb+ 4PtJPE5wrSoI9baEdM1PWC6scmE/kbqmakVKzsZWy57AlqK8yc54nQ7hYfBn9SNznPK1AAA1TNyKiRoi7ck6SC2spsA/TqnQ9g5lFjtwJpl1jtiIUO8KZbb1gTkr0Z9HNxBCMuBdB8GaMC40uPg352AdCTT2i/E9
'@thumb+ SNQgHX2QC6ERIFKD4BevcDkCSJFdQpz75W6vlZJTXVKAABTXZR635RAXGcg6B3LwBa+dMo9qsrRRJ1b2imOINdjsVAk0OaFB+/ee1JXQV61wOgT2xVWKbkUnOHbsR8j6uHiZN36lPHjWSFpYMDOHWKelBbcSWAee
'@thumb+ VmeRPIaVrVw2MRWeIUo4MQfV8M1JF0wTFQW3E2ADrzqrDb9dPkNG96hoiIrIYUI0mWQ9U0WJWtGFJO/V07E8Cycotca1NOI1UNEeGZDcm2dqKsUdXB8E9fCdpJHAUwrzyEJY572an7CVV2kfYMGcJZluOw7MTQL4
'@thumb+ piC+Vixm6WNyinYi8AkvPMcrTtTslppKphw8X8ljQR/oEdk/eSiTSLrTYbJN7HkmDcFEjSxAtzQ06Dqz8b/S7zYkEzM+ducBNw1SD59p12Au/+NNGmGpxQ9g13xHJaUpo69A5/sfbo/DhKhWTUxIPKNsv9L3h67E
'@thumb+ lev3Q7c+0SVDwCEtcxNp5esesq71Bt24Ddh84RzV368aPp2BlQuc6mKG4g1qr5BvO5hESuNexkPg2FqdzH53zpAYFU8x3mdQqJXGfYweTPXk6zKfLRfiHe71QIiUxLBCTwwmDo3LExqiwIwzU/wGMT8XzJaXyiKw
'@thumb+ 4I3/bbfC3Rmc+vnMY3ujz47xBiuXZsQeQ0W2Mqg0TtA5YQ6ENF7Ep8Fg5NC0fQNcHhXFFPXwSr7jRU/QM8z3jB1f8Ig/EHzI2ZJCjm+fAAAAAASUVORK5CYII=
