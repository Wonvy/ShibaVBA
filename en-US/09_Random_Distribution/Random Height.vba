'@id random-height
'@name Random Height
'@desc ShibaPPT - Random Height
'@author Xiaowan Briefing
'@icon mso:SizeToControlHeight

Option Explicit
Option Base 0

Public Sub Run_bt_Random_Height()
    mu_random "bt_Random_Height"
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAARwSURBVFhHYxi0gF/NlyfSWk
'@thumb+ 4gICBAydXVVTQqKsrI2dmZLzo62jAwMFAiKChILiwsTNvOzo4/NjbWGCgnFB4ergFUrwoEUkpKSsoiIiJK6BgkrqWlJQu1BjvwrF5f6duy94p3alNihIeNrq+vrzLQ4mB3d3eJmJiYIKAlGqGhoUYRERHuTk5OUn
'@thumb+ FxcaE+Pj6yQAc4eXt72y9ZsuTU5cuXf1y4cOE7OgaJr1y58irQGjaIbWjArXJ9UUDbvv8hvSf++7TsuWtfuVkbKkU0OHz48PX/eMDp06fvA5VhOsATZHn7/v/+rXv/+zZu/x/Ydfi/T/POJ87Fi02gSogBjPv377
'@thumb+ 8MtQsrOH78+G2gOmQH1DC6V28o9Af6PKj7yH+/lt3/fYAOAPGDe48D2TueuFasNoMqJgRId4BBULWcV+2m36H9p/+7V6+74lW3+Ulgx8H/HlXrznvVbXkXMeXSf9eyFZugygkB0h1gGFKhDAp274atlzV9C5XdK1
'@thumb+ efDJ984b9d1oxKm6wZ7kFdR/67la/YD1VOCJDuAIuEdh238pXnDOO6lEB896q1V8Inn//vVDC/FcR3KlyQ7Vy4aAOITQQg3QEmMW1Cav758lAuo3vVGrADHPPmt0PFGDS981SgTEKAnESIClyr1t2KnHXrv23eYr
'@thumb+ gDSABkpAFDQxYdHR1FGRkZUGmlbBpWMdk2tXeTvmdKFqz00tTUFIcqJwRIdwDI8g0bNny4dOkSuLS6cfXSi1tXLjy5duXiWxD/6tWrP2bMmLEOqpwQIN0B0tLSykBL/kDlsYJtQABVTgiQ7gBQ0IN8CpXHCjZt2r
'@thumb+ QZqpwQGHXAEHQAKBFev463Bv2/devWXVDlhADpDgC1UFatWnUVWE/fAUmeO3383LmTR86cOXX8Moh/9uzZu1OmTJkFVU4IkO4AKGAFYpAgu15US79N/qL1ss55cTAxIGYBYmIA2Q6AA4/qdfdi5tz971iwqAcqRA
'@thumb+ og3QGG0S0S5lFNRlAu1srIKLreHMokBEh3gGVSt7ZH5dqH1hnTwJbAHVCwoBnEdy5Z2u5cvGQ3iE0EICMEwA2SPaBm2HOT8HpL9ypQg+T8f9vs6fWO+fMSQyecAbaIlu+FKicESHeAXkiVFLBJ9il0wun/XnWbnn
'@thumb+ rXb3kNag8Cxe75NGz7CWoduZauWAlVTgiQlwiBURDu27L7R1D3UWCjdBe4VezfthfYKAU2zxu2X3QpXUr7BolLxeoI39Y9P0BNc9+m7f+DgY4BRssl25xZClAlxADyHQACrpWrwCERBox336ZdZywKV0pBpYgGBw
'@thumb+ 8evAO1Cys4derUE6Ay7A4AAdfyVfHejbt2uETn+3o7mukB+38qfn5+Iba2thJAOtjFxUUD2AUzAnbHPCwsLKSAXbUIIC0H5DsB+4j28+bN2wwsPcGlKjoGiS9atAiUoEEFH36QCiz9gBYJADunXKAOKdAB7CDa3t
'@thumb+ 6eOyQkhA/IFgWJAdlS5ubmHEAHCIM6qUCtoFIT5ENcmLDl9AEMDADvUAjT9afosAAAAABJRU5ErkJggg==
