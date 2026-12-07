'@id random-text-outline-color
'@name Random Text Outline Color
'@desc ShibaPPT - Random Text Outline Color
'@author Xiaowan Briefing
'@icon mso:TextOutlineColorPicker

Option Explicit
Option Base 0

Public Sub Run_bt_Random_TextLineColor()
    mu_random "bt_Random_TextLineColor"
End Sub

Sub mu_random(controlTag As String)
    On Error GoTo hexit
    Dim oSld As slide
    Dim oShp As shape
    Dim oShpFirst As shape
    Dim r, G, b As Integer
    Dim i, oCount As Integer
    Dim sWidth, Bwidth, sHeight, Bheight, s_top, b_Top, s_left, b_left As Integer
    
    Dim oCenterX, oCenterY As Double
    
    If ActiveWindow.Selection.Type = ppSelectionNone Then Exit Sub
    oCount = ActiveWindow.Selection.ShapeRange.count
    
    Select Case controlTag
        
        ' 形状填充 -----------------------
        Case "bt_Random_ShapeFillColor"
            For Each oShp In ActiveWindow.Selection.ShapeRange
                r = Int(Rnd() * (255 - 0 + 1) + 0)
                G = Int(Rnd() * (255 - 0 + 1) + 0)
                b = Int(Rnd() * (255 - 0 + 1) + 0)
                With oShp
                    If .Fill.Visible = msoTrue Then
                        .Fill.foreColor.RGB = RGB(r, G, b)
                    End If
                End With
            Next
            
            ' 形状轮廓 -----------------------
        Case "bt_Random_ShapeLineColor"
            For Each oShp In ActiveWindow.Selection.ShapeRange
                r = Int(Rnd() * (255 - 0 + 1) + 0)
                G = Int(Rnd() * (255 - 0 + 1) + 0)
                b = Int(Rnd() * (255 - 0 + 1) + 0)
                With oShp
                    If .line.Visible = msoTrue Then
                        .line.foreColor.RGB = RGB(r, G, b)
                    End If
                End With
            Next
            
            ' 文字填充 -----------------------
        Case "bt_Random_TextFillColor"
            For Each oShp In ActiveWindow.Selection.ShapeRange
                With oShp
                    If .HasTextFrame Then
                        r = Int(Rnd() * (255 - 0 + 1) + 0)
                        G = Int(Rnd() * (255 - 0 + 1) + 0)
                        b = Int(Rnd() * (255 - 0 + 1) + 0)
                        .TextFrame.TextRange.Font.Color.RGB = RGB(r, G, b)
                    End If
                End With
            Next
            
            ' 文字轮廓 -----------------------
        Case "bt_Random_TextLineColor"
            For Each oShp In ActiveWindow.Selection.ShapeRange
                r = Int(Rnd() * (255 - 0 + 1) + 0)
                G = Int(Rnd() * (255 - 0 + 1) + 0)
                b = Int(Rnd() * (255 - 0 + 1) + 0)
                With oShp
                    If .line.Visible = msoTrue Then
                        .line.foreColor.RGB = RGB(r, G, b)
                    End If
                End With
            Next
            
            
            
            ' 大小 -----------------------
        Case "bt_Random_Size"
            
            If oCount > 1 Then
                
                Set oShpFirst = ActiveWindow.Selection.ShapeRange(1)
                With oShpFirst
                    sWidth = Int(.width)
                    Bwidth = Int(.width)
                    sHeight = Int(.height)
                    Bheight = Int(.height)
                    s_top = Int(.top)
                    b_Top = Int(.top)
                    s_left = Int(.left)
                    b_left = Int(.left)
                End With
                
                For i = 2 To oCount
                    With ActiveWindow.Selection.ShapeRange(i)
                        If .width < sWidth Then: sWidth = .width
                        If .width > Bwidth Then: Bwidth = .width
                        If .height < sHeight Then: sHeight = .height
                        If .height > Bheight Then: Bheight = .height
                    End With
                Next
                
                For Each oShp In ActiveWindow.Selection.ShapeRange
                    With oShp
                        .LockAspectRatio = msoTrue
                        oCenterX = .left + .width / 2
                        oCenterY = .top + .height / 2
                        .width = Int(Rnd() * (Bwidth - sWidth + 1) + sWidth)
                        .height = Int(Rnd() * (Bheight - sHeight + 1) + sHeight)
                        .left = oCenterX - .width / 2
                        .top = oCenterY - .height / 2
                    End With
                Next
            End If
            
            ' 宽 -----------------------
        Case "bt_Random_Width"
            If oCount > 1 Then
                Set oShpFirst = ActiveWindow.Selection.ShapeRange(1)
                With oShpFirst
                    sWidth = Int(.width)
                    Bwidth = Int(.width)
                    sHeight = Int(.height)
                    Bheight = Int(.height)
                    s_top = Int(.top)
                    b_Top = Int(.top)
                    s_left = Int(.left)
                    b_left = Int(.left)
                End With
                
                For i = 2 To oCount
                    With ActiveWindow.Selection.ShapeRange(i)
                        If .width < sWidth Then: sWidth = .width
                        If .width > Bwidth Then: Bwidth = .width
                        If .height < sHeight Then: sHeight = .height
                        If .height > Bheight Then: Bheight = .height
                    End With
                Next
                
                For Each oShp In ActiveWindow.Selection.ShapeRange
                    With oShp
                        .LockAspectRatio = msoFalse
                        oCenterX = .left + .width / 2
                        oCenterY = .top + .height / 2
                        .height = Int(Rnd() * (Bheight - sHeight + 1) + sHeight)
                        .top = oCenterY - .height / 2
                    End With
                Next
            End If
            
            ' 高 -----------------------
        Case "bt_Random_Height"
            If oCount > 1 Then
                Set oShpFirst = ActiveWindow.Selection.ShapeRange(1)
                With oShpFirst
                    sWidth = Int(.width)
                    Bwidth = Int(.width)
                    sHeight = Int(.height)
                    Bheight = Int(.height)
                    s_top = Int(.top)
                    b_Top = Int(.top)
                    s_left = Int(.left)
                    b_left = Int(.left)
                End With
                
                For i = 2 To oCount
                    With ActiveWindow.Selection.ShapeRange(i)
                        If .width < sWidth Then: sWidth = .width
                        If .width > Bwidth Then: Bwidth = .width
                        If .height < sHeight Then: sHeight = .height
                        If .height > Bheight Then: Bheight = .height
                    End With
                Next
                
                For Each oShp In ActiveWindow.Selection.ShapeRange
                    With oShp
                        .LockAspectRatio = msoFalse
                        oCenterX = .left + .width / 2
                        oCenterY = .top + .height / 2
                        .width = Int(Rnd() * (Bwidth - sWidth + 1) + sWidth)
                        .left = oCenterX - .width / 2
                    End With
                Next
            End If
            
            ' 位置
        Case "bt_Random_Position"
            If oCount > 1 Then
                Set oShpFirst = ActiveWindow.Selection.ShapeRange(1)
                With oShpFirst
                    sWidth = Int(.width)
                    Bwidth = Int(.width)
                    sHeight = Int(.height)
                    Bheight = Int(.height)
                    s_top = Int(.top)
                    b_Top = Int(.top)
                    s_left = Int(.left)
                    b_left = Int(.left)
                End With
                
                For i = 2 To oCount
                    With ActiveWindow.Selection.ShapeRange(i)
                        If .top < s_top Then: s_top = .top
                        If .top > b_Top Then: b_Top = .top
                        If .left < s_left Then: s_left = .left
                        If .left > b_left Then: b_left = .left
                    End With
                Next
                
                For Each oShp In ActiveWindow.Selection.ShapeRange
                    With oShp
                        .left = Int(Rnd() * (b_left - s_left + 1) + s_left)
                        .top = Int(Rnd() * (b_Top - s_top + 1) + s_top)
                    End With
                Next
            End If
            
            
    End Select
    
hexit:
End Sub

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAP5SURBVFhH7ZZ7SORVFMdnNz
'@thumb+ V2QsMHmomEJGkOOtSo4QvxLbqiND5a0/9UMBBXRLRScFVSQUyGJLPWxbDRRQ3BAV8YrZqQZoktDsjIjI9Zy9fkOA9nVv31PTO3/qiFVp35I/ADh2HuOfece3/3nHMv739JSEhIXEJCgiQlJeWLpKSk7piYmHKhUO
'@thumb+ jB1PbF19fXOycnp31kZOTB0tLSpwsLC5LW1tYvExMTi6B+wWplR0QikbilpUVmMpkU5+fnuyQKhUJeWFgohdrFamU/XoyLi/t4ampqHYHNHMNoNHINDQ2P/P39w5mdffDy8hIUFRXd39raUlFguVyu3dvbM2Ax3P
'@thumb+ j4+Ep8fPxHzNQ+BAYGZnV1dckR8I+joyOura3tt9nZ2UNajEqlMuIYvubz+XZLxpczMjIa5+fnf6WA6+vrZrFYrO7p6Tmm/waD4aSzs/MHgUDwLrO3LQ4ODoKqqqrvEEhNAScnJzeQ+V81NTV9f3h4aMJXOcXXOE
'@thumb+ ZJNsL8pnWWDQkLC8vHbhcpOIHS+zkoKCgqOzu7cXFx0URjyA1teXm51N3d/Q02zWbwc3NzH6ytrSkokFqtNpeUlMgwfiM4OPjO4ODg7pkVExb5BI0qzzrNRqD5iGpqasZ0Ot1TWsDExIQ6LS3tLum8vb2F9fX1sv
'@thumb+ 39fUtZIkd2s7Ky7kH1EultQnR0dNXo6Ohj7PCUgiD7tzD8llXL46Wnp3++urpqOQatVqurq6tbcHR0DGDqq0FllZeXdx/dTk8BdnZ2NJWVlb+j5kdTU1N7k5OTezMzM1fHxsaUSETLIvr7+5UREREFzMXVCAgIuN
'@thumb+ 3R0fFIr9fryDl+T1Dz5s3NTUo6iyiVSu7g4OCYkoBs0KB2CwoKejH9ltXL5bmJnX44PT2txe4s5/884J7gkBc/+vj4CJify4Fz9C8rK/tmY2NjnxxrNBqDTCbTI+u54eHhv2VoaIgbGBjgVlZWLF2RgJ0qNjbWkq
'@thumb+ iXxs/P7zZa7yZ2fwI5m5ubM4aGhva4uLiIPT093/tLPDw8cjD2AZLvsdlsNtAC0Ck5HEMf3Fy6Gm4huRrQ3XbIIW48c3d39y/IiQym/ydO+fn5ny0vL2+TPUr2TCKR/IQbMpHpL8zrqP15lJWl1yP7ueLi4mFXV9
'@thumb+ dXmf5foDPe6evrU1NbpjkzMzOnUVFR9Ux9MSIjI9+XSqVKckSgwWhQcm1M/UycnZ1FOIYZ3JRHNGd7e5urqKj41snJ6TVm8vzgoomvrq4eR9Mx4AWkRzI+DA8Pf4epnwneC3wcW0ltbe1ae3u7sbm5WV1aWvqJm5
'@thumb+ vbK8zkQtyA0Mqp4wkh9Olp7L/gQ96EvA0Jgtj9mXbNNddccwV4vD8BOB99dHRcHMQAAAAASUVORK5CYII=
