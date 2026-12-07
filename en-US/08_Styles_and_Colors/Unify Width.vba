'@id unify-width
'@name Unify Width
'@desc Select multiple shapes. [Click] Force all shapes to match the width of the last selected shape. [Shift+Click] Match the width of the last selected shape while locking aspect ratio.
'@author Xiaowan Briefing
'@icon mso:ControlPropertyWidthValue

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

Public Sub Run_bt_UniformWidth()
    mu_Uniform "bt_UniformWidth"
End Sub

Sub mu_Uniform(controlTag As String)
    On Error GoTo hexit
    Dim oShp As shape
    Dim owidth As Double
    Dim oheight As Double
    Dim oAngle As Double
    Dim oCount As Integer
    Dim i As Long
    Dim pi As Double
    Dim oRatio As Boolean
    Dim oAdjustments As Double
    
    If isShiftPressed Then: oRatio = True
    pi = 3.14159265358979
    
    '设置标准尺寸
    If ActiveWindow.Selection.Type = ppSelectionNone Then Exit Sub
    
    oCount = ActiveWindow.Selection.ShapeRange.count
    With ActiveWindow.Selection.ShapeRange(oCount)
        owidth = .width
        oheight = .height
    End With
    
    
    
    Select Case controlTag
    
        '统一渐变/填充
        Case "bt_UniformShapeFill"
            
            Dim oShpR As ShapeRange
            Set oShp = ActiveWindow.Selection.ShapeRange(oCount)
            With oShp
                For i = oCount - 1 To 1 Step -1
                    PasteStyleFill oShp, ActiveWindow.Selection.ShapeRange(i)
                Next
            End With
    
    
        Case "bt_UniformSize"
            Unite_Size "Unify Size", owidth, oheight, oRatio
            
        Case "bt_UniformWidth"
            Unite_Size "Unify Width", owidth, oheight, oRatio
            
        Case "bt_UniformHeight"
            Unite_Size "Unify Height", owidth, oheight, oRatio
            
        Case "bt_Uniform4x3"
            Unite_Size "4:3", owidth, oheight, oRatio
            
        Case "bt_Uniform16x9"
            Unite_Size "16:9", owidth, oheight, oRatio
            
        Case "bt_Uniform9x16"
            Unite_Size "9:16", owidth, oheight, oRatio
            
        Case "bt_Uniform1x1"
            Unite_Size "1:1", owidth, oheight, oRatio
            
        Case "bt_UniformAngle"
            With ActiveWindow.Selection.ShapeRange(oCount)
                If .Type = 9 Or .AutoShapeType = -2 Then
                    If MsgBox("Yes = Overline, No = Underline", vbYesNo) = vbYes Then
                        oAngle = 360 - Atn(.height / .width) * (180 / pi)
                    Else
                        oAngle = Atn(.height / .width) * (180 / pi)
                    End If
                Else
                    'If .Type = 1 Then oAngle = .Rotation
                    oAngle = .Rotation
                End If
                For i = ActiveWindow.Selection.ShapeRange.count - 1 To 1 Step -1
                    With ActiveWindow.Selection.ShapeRange(i)
                        .Rotation = oAngle
                    End With
                Next
            End With
            
        Case "bt_Uniform_Shape_Round"
            Set oShp = ActiveWindow.Selection.ShapeRange(oCount)
            
            With ActiveWindow.Selection.ShapeRange(oCount)

                If .Type = 1 Or .Type = 13 Then
                    If .AutoShapeType = 5 Then
                        If .width > .height Then
                            oAdjustments = .Adjustments(1) * .height
                        Else
                            oAdjustments = .Adjustments(1) * .width
                        End If
                    End If
                End If
            End With
            
            
            For i = ActiveWindow.Selection.ShapeRange.count - 1 To 1 Step -1
                With ActiveWindow.Selection.ShapeRange(i)
                    '圆角
                    If .Type = 1 Or .Type = 13 Then
                        If .AutoShapeType = 5 Then
                            .Adjustments(1) = getShapeRound(.width, .height, oAdjustments)
                        End If
                    End If
                End With
            Next
            

 
    End Select
    Exit Sub
hexit: WriteLog "mu_Uniform", Err.Number, Err.Description
End Sub

Private Function PasteStyleFill(ShpA As shape, ShpB As shape)
    'On Error GoTo hexit
    Dim i As Long
    'MsgBox ShpA.name & "  " & ShpB.name
    With ShpA
        '形状填充
        If .Fill.Visible Then
            ' 有渐变
            If F_HasGradient(ShpA) Then
            Else
                If .Fill.foreColor.Type = 2 Then
                    ShpB.Fill.foreColor.ObjectThemeColor = .Fill.foreColor.ObjectThemeColor
                    ShpB.Fill.foreColor.brightness = .Fill.foreColor.brightness
                Else
                    ShpB.Fill.foreColor.RGB = .Fill.foreColor.RGB
                End If
            End If
        End If
    End With
    Exit Function
hexit:     WriteLog "PasteStyleFill", Err.Number, Err.Description
End Function

Function Unite_Size(ByVal oType As String, ByVal owidth As Double, _
        ByVal oheight As Double, _
        ByVal oRatio As Boolean) _
        As Boolean
    On Error GoTo hexit
    Dim i As Integer
    Dim oShp As shape
    Dim oSld As slide
    
    For i = ActiveWindow.Selection.ShapeRange.count To 1 Step -1
        With ActiveWindow.Selection.ShapeRange(i)
            .LockAspectRatio = oRatio
            Select Case oType
                Case "Unify Size"
                    .width = owidth
                    .height = oheight
                Case "Unify Width": .width = owidth
                Case "Unify Height": .height = oheight
                Case "4:3": .height = .width / (4 / 3)
                Case "16:9": .height = .width / (16 / 9)
                Case "9:16": .height = .width / (9 / 16)
                Case "1:1": .height = .width
            End Select
            If .Type = msoPicture Then
                '.Tags.Add "Size", "y"
            End If
        End With
    Next
    
    Exit Function
    'ActiveWindow.Selection.Unselect
    For Each oShp In ActiveWindow.Selection.SlideRange(1).Shapes
        With oShp
            If oShp.Tags("Size") = "y" Then
                'oShp.Select msoTrue
                If .Type = msoPicture Then Application.CommandBars.ExecuteMso "PictureFillCrop"
                oShp.Tags.Delete "Size"
            End If
        End With
    Next
    'ActiveWindow.Selection.Unselect
    Exit Function
hexit: WriteLog "Unite_Size", Err.Number, Err.Description
End Function

Public Function getShapeRound(owidth As Double, oheight As Double, oAdjustments As Double) As Double
    Dim Rounded_Rruler As Double
    Dim LastNumber As Double
    If owidth > oheight Then
        Rounded_Rruler = oheight
    Else
        Rounded_Rruler = owidth
    End If
    LastNumber = oAdjustments / Rounded_Rruler
    If LastNumber < 0 Then LastNumber = 0
    getShapeRound = LastNumber
End Function

Public Function F_HasGradient(shp As shape) As Boolean
    Dim GradientStopCount As Long
    On Error Resume Next
    GradientStopCount = shp.Fill.GradientStops.count
    On Error GoTo 0
    If GradientStopCount <> 0 Then
        F_HasGradient = True
    Else
        F_HasGradient = False
    End If
End Function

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
