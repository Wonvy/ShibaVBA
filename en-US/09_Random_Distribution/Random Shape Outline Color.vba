'@id random-shape-outline-color
'@name Random Shape Outline Color
'@desc ShibaPPT - Random Shape Outline Color
'@author Xiaowan Briefing
'@icon mso:ShapeOutlineColorPicker

Option Explicit
Option Base 0

Public Sub Run_bt_Random_ShapeLineColor()
    mu_random "bt_Random_ShapeLineColor"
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAHLSURBVFhHYxhwkJCQoBIXF6
'@thumb+ c1EDg5OVmZITU1NRfIcY2Pj3enJwbZmZGRUc6QlpZmAQ0MugOg5z0Y0tPT7aF8ugOg3X4D7YBgujvAJmWyqnfDlk12uQsc0v3N5enuAPeKld0xs2//923a8c6haKkb3RxgEVIl5du8a5Vt1pQoz+r1a6Jn3vjvUb
'@thumb+ V2BV0cYBJfL+5dt+VU+KTzQJ/vemibPSPOvWpNhXlyvSDNHQCzPLjnGCjY/4dPvvDfo3L1PKg0OCXSzAFgy+u3nIRYvvN/SO/x/57V6zaaRtXzQpXQzgHYLd+wUUrKnAOqBAJo4QCTUCItBwFqOwC75Rs3YLUcBK
'@thumb+ jpAOyWr8dtOQhQywHY43z9BhkZW3aoEuyAGg6wTpwo4lW76QrE8h3EWw4CVHAAo35IsaZn7cZ9Ib0nSLMcBCh1gEvZCnPf1t3n7NKm+njWbdrrVbtxB9GWg0BWVpY1lEkysLW1ZfZp2Lohbt79/141G09quWXKSJ
'@thumb+ kH405w2ACweZTq4+Pj5O/vTzT29fV193R2VlX1qRcGVijXgfE+wblouSrUSNJAcHCwSEhIiBQpODw8XAboEH4Ghv8MJPt4FIyCUTAKBhdgYAAAw7xVKZBPOOcAAAAASUVORK5CYII=
