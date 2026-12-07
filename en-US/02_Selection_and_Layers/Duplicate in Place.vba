'@id duplicate-in-place
'@name Duplicate in Place
'@desc [Click] Duplicate selected layers at the top of the z-order. [Shift+Click] Duplicate selected layers a specified number of times. [Ctrl+Click] Duplicate selected layers one level above. [Alt+Click] Duplicate selected layers one level below.
'@author Xiaowan Briefing
'@icon mso:OmsScanImage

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

Sub bt_ShapeCopy()
    On Error GoTo hexit
    Dim oSld As Object
    Dim oShp As shape
    Dim oShR As ShapeRange
    Dim x As Long
    Dim i, o As Integer
    Dim oCount As Integer
    Dim oText As String
    Dim IsCtrl As Boolean
    Dim IsAlt As Boolean
    Dim IsShift As Boolean
    If isCtrlPressed Then IsCtrl = True
    If IsAltPressed Then IsAlt = True
    If isShiftPressed Then IsShift = True
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then Exit Sub
    Set oSld = ActiveWindow.View.slide
    
    If IsShift = True Then
        oText = InputBox("Duplicate layer: ", "Please enter the number of copies to duplicate")
        If oText = "" Then Exit Sub
        Set oShR = ActiveWindow.Selection.ShapeRange
        
        oCount = ActiveWindow.Selection.ShapeRange.count
        For i = oCount To 1 Step -1
            Set oShp = ActiveWindow.Selection.ShapeRange(i)
            For o = 1 To val(oText)
                With oShp.Duplicate
                    
                    .name = oShp.name & "_" & o
                    .left = oShp.left
                    .top = oShp.top
                    
                    If IsCtrl Then '图层上
                        .name = oShp.name & "+"
                        While .ZOrderPosition > oShp.ZOrderPosition + 1
                            .ZOrder msoSendBackward
                        Wend
                        .ZOrder msoBringForward  '上移一层
                    Else
                        If IsAlt Then  '图层下
                            .name = oShp.name & "-"
                            While .ZOrderPosition > oShp.ZOrderPosition
                                .ZOrder msoSendBackward
                            Wend
                        Else   '图层置顶
                            .name = oShp.name & "+"
                            .ZOrder msoBringToFront
                        End If
                    End If
                    
                End With
            Next
        Next
        
        
    Else
        
        For Each oShp In ActiveWindow.Selection.ShapeRange
            With oShp.Duplicate
                .left = oShp.left
                .top = oShp.top
                
                If IsCtrl Then '图层上
                    .name = oShp.name & "+"
                    While .ZOrderPosition > oShp.ZOrderPosition
                        .ZOrder msoSendBackward
                    Wend
                    .ZOrder msoBringForward  '上移一层
                Else
                    If IsAlt Then  '图层下
                        .name = oShp.name & "-"
                        While .ZOrderPosition > oShp.ZOrderPosition
                            .ZOrder msoSendBackward
                        Wend
                    Else   '图层置顶
                        .name = oShp.name & "+"
                        .ZOrder msoBringToFront
                    End If
                End If
                
                .Tags.add "copy", "1"
            End With
        Next
        
        ActiveWindow.Selection.Unselect
        For Each oShp In oSld.Shapes
            With oShp
                If .Tags("copy") = "1" Then
                    .Select msoFalse
                    .Tags.Delete ("copy")
                End If
            End With
        Next
        
        
    End If
    
    Exit Sub
hexit:     WriteLog "bt_ShapeCopy", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAOWSURBVFhH7ZZtSFNRGMdvX4
'@thumb+ ooJOhTESbYh4oiJHpBKs35srdmmqXLikgqs2WhuFWbU1e2lWtRqfkSOmfafFl3W25WtulyyrQP09Rpfqgo1MAog7Jly6czdkI0rWjXPvmDP3ec+5zz273nOWPEHHP8RCgUrlCr1TdJkqzUaDR3ZiM6na5SpVLJuV
'@thumb+ zuUqydoLa2Vgn/ibKysqtYO4Fer1fh+7MOehs3sHYCiUTCGBoawiWzR39/vysxMXEL1k5ifmNjYzeumzXMZvMT5JrnUU6htLRU5HK5cCn1OJ1OUCgUPKz7lYSEhNUOh2MU11OO3W4f5nA4y7BuelAzanE95Wi1Wh
'@thumb+ XWzIxcLt83MjKCp1DH4OAg8Pl8OtbMjJ+fn4/Vah3A8yjDYrH0oeUXeCx/gKytOtLd8VTT6+gxjo+PG8dc3/8pTudXY1eH3dDXba+pUCkP4uX/ggCZT9h53TW62GCLkTa0nyqwtv0uJ281tyXlTw4PjcfLTe3h6Y
'@thumb+ ZWGl8jQqtOf/Sm4usbMZ8pvv94d44NGBITNPUMwzf0CsfGZ84XdHJHp8Q9/nzoM8QpmoEtawGWWP/nBnQTdq76SnROC+w8XwdFDxyeDfQCc+cARIjrIVLWDGH86jSsmZ6QM8o9kZfMQEuvh5TbreAcQ49CAXl13R
'@thumb+ AiegC7LjZ8DU2pCMe6yexILlnFzqp/y7xghr3SR/Di7Uc83XtGnd/gdGELhGeZgZ1peL2dV+SHtR4CjmYsZIh0TVFXrMDMNEJT1yCeSh1vhj/B/hwT7EJbwcowmIKSchdhPUEwRNrrcbnPgJltgQuaXnjvBBhGP8
'@thumb+ hU5uMYQGXLALAvWSAWuSLOqqVYTxBBvGIBLUVlCD5VomXzy0kWCj1V5WWUJINfXscUVDx0hyWoMHLOlpMhZ0q1tJRyXfDJwmisJ+ah5quhi8j2CIHaFpp217Yz1fvQ0qpsqK+MgcfylYHH88q2nSjUhKapbWHIgY
'@thumb+ 55ezCv+Dr2u7eAfBKX1wVRMgtEXaYmsTc7ICS5JG+x77ol7mw9LOXukbdCNOozbn4PhPKrSrCeILYlF69HjfEy5qoNIrNNwLn4GF29y25pIzDT9e/ownud7qA+e+Uei1G0AWr4tq3Hby3Heg9bknL90YRq9EU+s8
'@thumb+ T3Xeizl9G52FlG9DANOI+AlWn4wBBqCzZyM379V/yTgAMZ/psOSdZujs9eQ2U2HZKt3RArWIk1c8yBIYgfvCDfAAvckSEAAAAASUVORK5CYII=
