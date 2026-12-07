'@id random-width
'@name Random Width
'@desc ShibaPPT - Random Width
'@author Xiaowan Briefing
'@icon mso:SizeToControlWidth

Option Explicit
Option Base 0

Public Sub Run_bt_Random_Width()
    mu_random "bt_Random_Width"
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAARuSURBVFhHYxgUwNDQkEVHR0
'@thumb+ dRRkZGSUREhKYYCJS1tLRkoVZDAMjyDRs2fLh06dL3Cxcu0BRfvnz5x8qVK68CrWWD2A4E0tLSylevXv3zn07g9OnT94HWIhwACnqQ66DyNAfHjx+/DbR21AGjDkA4AJQLbty4AZWmPTh58uRzoLUIB2hoaEjMmD
'@thumb+ Fj/RYg2LRp02ZaYqAVWydPnjwbaC0LxHYgCAsL0zY2NraHcmkOgCWhY2BgoCiUy8AQFBSkGBERYQbl0hx4eHiYe3t7C0C5DAyurq6ivr6+ylAuzYGdnZ0K0E4uKJeBAeh747i4uGAol+bAz88vBBgFElAuA4Ozsz
'@thumb+ Ofra0tQoDGAFj7Sri7uyNyQVRUlFFMTEwQlEtzAIz/YJQQAHECAgI0oFyaAxcXFw17e3tuKBecC+RCQ0ONoFyaA2AIGIGiHcqFlAPAKHCHcmkOfHx8PFDKAWC24HdycpKCcpEBo5SUFIecey4iwQDFcGAmKA0G5s
'@thumb+ EFHEAKpA8kjgIsLCykgImeHcoFZ0MzYDaMgHIZXEpX+nrWbjzv3bD1lkvpssM6IaVqIHFgaSmzePHic4cPH76yf//+y8j4yJEjV+bOnbsNqAxcxJrENFu6V64+79Ow7YZH9frjTmVLTUHiIAAMgUgvLy+Eh4HxIQ
'@thumb+ QUBDcU3SpWe/s27/ocPuXCf9+mnd+dixZ6gxUBAajSun79OrRKwQTASuYpUBk8tFxKlqQEdBz4Hz7p/H+fph1PnIsXm4DEHR0d5czNzUEhBAGRQUHq0e5Gho7VWx39mnd/Du459h/o+7vGETUGUCVgIMjAIAWstn
'@thumb+ 9A7cMAx44fvwNVCgeWSX1eQA+9DO45DnaETeVGXW9zDSOgh4WhSoAOiPQW8M6fnO/bsvtdINDF/m17/3vVrL/iWrp0pmvpsiWuZUBctW6JYUBu1Y0rl15D7cMAZ08dv6gb2lDgXr1+GVhP2fLFriVLZnnVbn7g37
'@thumb+ rnf2DXYaAjdj10Tm2NzEUuiBScy/k867c+Duk98d+3cft/n8Zt/4OAiiOmXobjqNl3/1sntu25fe3iY6h9GODimWMnzVKnHYid9xBFb0D7AbCZILPDJp7971G76QjUaiioqWF0r14TAwyBHwHt+/+DXOtZu+GmW+
'@thumb+ nyZa6lyzeDceW6zUaBBU3Xr156BbUPA5w7deKCbnhDFTAEtoL1lCzb5FyydAUwBJ6AQ6Dz4H/f5p1v3MpWukBtRgUuFasjfFv3/ICkgS239H0LtKBSYACsP2XOk5gGTGKbnX2atr8AmQlMC69dSpfaQaWwA9fKVe
'@thumb+ GgkAifDE657+zz58MbKoRywalTp54AlbFCVDMwOBUuCvdr3fMnbNI5UI4ibDkMuFSsjPCu23QDGG+PgZqOGIZXK4HEQX26VatWXQX2bO6AGpbI+OzZs3cWLVq0F6gM7ADjyBZTt4pVl70btj30qt10wbl8OcktLl
'@thumb+ CBwqbokcMLLdVgAJR6cWG473Wii7nULH15gEyQOEZpOEgAAwMAJ34MpzFe7LsAAAAASUVORK5CYII=
