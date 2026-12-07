'@id reset-text-box
'@name Reset Text Box
'@desc Select multiple text boxes. [Click] Extract only the text content and color into fresh text boxes and automatically delete the original ones.
'@author Xiaowan Briefing
'@icon mso:NewNote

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

Public Sub bt_TextTypeChange()
    On Error GoTo hexit
    Dim oSld As slide
    Dim oShpNew As shape
    Dim oShpR As ShapeRange
    Dim oSldR As SlideRange
    Dim i As Long
    Dim oShift As Boolean, oCtrl As Boolean, oAlt As Boolean

    ' 检查键盘状态
    oShift = isShiftPressed
    oCtrl = isCtrlPressed
    oAlt = IsAltPressed
    
    ' 重置选中文本框
    If ActiveWindow.Selection.Type >= ppSelectionShapes Then
        Set oSld = ActiveWindow.Selection.SlideRange(1)
        Set oShpR = ActiveWindow.Selection.ShapeRange
        ActiveWindow.Selection.Unselect
        For i = oShpR.count To 1 Step -1
            Set oShpNew = TextReSet(oSld, oShpR(i), oShift)
            If Not oShpNew Is Nothing Then
                oShpNew.Select msoFalse
            End If
        Next
        Exit Sub
    End If
    
    ' 重置幻灯片文本框
    If ActiveWindow.Selection.Type = ppSelectionSlides Then
        Set oSldR = ActiveWindow.Selection.SlideRange
        If MsgBox("You selected " & oSldR.count & " slide(s). Reset all text boxes (excluding groups)?", vbYesNo, "Reset Text Box") = vbYes Then
            For Each oSld In oSldR
                For i = oSld.Shapes.count To 1 Step -1
                    TextReSet oSld, oSld.Shapes(i), oShift
                Next
            Next oSld
        End If
        Exit Sub
    End If
    Exit Sub

hexit:
    WriteLog "bt_TextTypeChange", Err.Number, Err.Description
End Sub

Function TextReSet(ByVal oSld As slide, ByVal oShp As shape, Optional oShift As Boolean = False) As shape
    On Error GoTo hexit
    Dim oShpNew As shape
    Dim oTrg As TextRange
    Dim i As Long

    With oShp
        If .HasTextFrame Then
            If Len(.TextFrame.TextRange.Text) > 0 Then ' 包含文字或空格
                Set oTrg = .TextFrame.TextRange
                ' 创建新的文本框
                Set oShpNew = oSld.Shapes.AddTextbox(msoTextOrientationHorizontal, _
                    .left, .top, .width, .height)


                ' 保留原始的图层名称和层级位置
                oShpNew.TextFrame.TextRange.ParagraphFormat.Alignment = oShp.TextFrame.TextRange.ParagraphFormat.Alignment
                oShpNew.name = .name
                oShpNew.ZOrder msoSendToBack
                For i = 1 To .ZOrderPosition - 1
                    oShpNew.ZOrder msoBringForward
                Next i
                
                ' 复制文本内容和属性
                With oShpNew.TextFrame.TextRange
                    .Text = oTrg.Text
                    .Font.size = oTrg.Font.size
                    If oShift Then
                        .Font.Color = RGB(0, 0, 0)
                    Else
                        CopyTextAttributes oTrg, oShpNew.TextFrame.TextRange
                    End If
                End With
                
                ' 删除原始文本框
                .Delete
                
                ' 设置默认文本框属性并保留对齐方式
                 SetDefaultTextBoxProperties oShpNew
            End If
        End If
    End With
    Exit Function

hexit:
    WriteLog "TextReSet", Err.Number, Err.Description
End Function

Sub CopyTextAttributes(ByVal srcRange As TextRange, ByVal destRange As TextRange)
    Dim i As Long
    For i = 1 To srcRange.Characters.count
        With destRange.Characters(i).Font
            .Bold = srcRange.Characters(i).Font.Bold
            .Underline = srcRange.Characters(i).Font.Underline
            .Italic = srcRange.Characters(i).Font.Italic
            .Color = srcRange.Characters(i).Font.Color
        End With
    Next i
End Sub

Sub SetDefaultTextBoxProperties(ByVal oShp As shape)
    With oShp.TextFrame
        .MarginBottom = 3.6
        .MarginTop = 3.6
        .MarginRight = 7.2
        .MarginLeft = 7.2
    End With
    
    With oShp.TextFrame2
        .ThreeD.Visible = msoFalse
        With .TextRange
            .Font.line.Visible = msoFalse
            .Font.Reflection.Type = msoReflectionTypeNone
            .Font.Glow.Radius = 0
            .Font.Shadow.Visible = msoFalse
        End With
    End With
    
    With oShp
        .Fill.Visible = msoFalse
        .line.Visible = msoFalse
        .ThreeD.Visible = msoFalse
        .Shadow.Visible = msoFalse
        .Reflection.Type = msoReflectionTypeNone
        .Glow.Radius = 0
        .SoftEdge.Radius = 0
    End With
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAHKSURBVFhHYxgUIDXVkGVafZ
'@thumb+ DiguYApRk0xrPbQpQn1PvIQq2GgLn13or395R9eH2s9vuzQ1U0xe9P1v24tb34KtBaNojtQLCo3lf52eGqPz8vtfz/fLaRpvjftfb/j/aV3wdai3AAKOhBrgMpeHuijqb4x8WW/w/2lN8GWjvqgFEHjDpg1AGjDh
'@thumb+ h1wKBzQOWPL+ca/787WYcTYzOQVIzbAQcrf+ALgXcn6/+DHIhNjhSM1QGVyU5i++anrji8NG3p/oWpizHwotQlO+cmTju7JmfTtwvNWA0mFmN1QK67O9uVLYVzvpxr+v/6WM33F0eqv79Ewu9O1H1/uK/iwa45ST
'@thumb+ O+nm/CajCxGKsDQCDOVob9/q6y5f9vdv7/eKbh//tT9XAMchgwkb4GhsYCEBubwcRinA6AAta7u0uW/r/eDrYYpunTmcb/Tw9WvaSHA0CA9faO0mX/r3fAHUFvB4AASkgMhANAAB4SIEsHwgEgAAmJ2110S4TYAO
'@thumb+ u93aWrgA74c2hx+vL/NzrAhpCLQZ55tK/iCdBcoh3AYCsjw35ubV4PsByYDHTIHZAPyMWvjtbcubqpYC/QWFaI6aQBFiAGuZxSTJblNAAMDACwF4c+QfJVJwAAAABJRU5ErkJggg==
