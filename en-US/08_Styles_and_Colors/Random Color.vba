'@id random-color
'@name Random Color
'@desc Apply random colors to the selected shapes.
'@author Xiaowan Briefing
'@icon mso:ObjectFillMoreColorsDialog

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

Sub bt_ColorRandom()
    On Error GoTo hexit
    Dim oShp As shape
    Dim colorshp As shape
    Dim oGdiStop As GradientStop
    Dim r As Integer
    Dim G As Integer
    Dim b As Integer
    Dim oShift As Boolean
    Dim oCtrl As Boolean
    Dim oAlt As Boolean
    
    If isShiftPressed Then oShift = True
    If isCtrlPressed Then oCtrl = True
    If IsAltPressed Then oAlt = True
    
    If ActiveWindow.Selection.Type = ppSelectionNone Then Exit Sub
    For Each oShp In ActiveWindow.Selection.ShapeRange
        ' 渐变色
        If F_HasGradient(oShp) Then
            For Each oGdiStop In oShp.Fill.GradientStops
                r = Int(Rnd() * (255 - 0 + 1) + 0)
                G = Int(Rnd() * (255 - 0 + 1) + 0)
                b = Int(Rnd() * (255 - 0 + 1) + 0)
                oGdiStop.Color.RGB = RGB(r, G, b)
            Next
        Else
            r = Int(Rnd() * (255 - 0 + 1) + 0)
            G = Int(Rnd() * (255 - 0 + 1) + 0)
            b = Int(Rnd() * (255 - 0 + 1) + 0)
            If oShift Then
                oShp.TextFrame.TextRange.Font.Color = RGB(r, G, b)
            Else
                oShp.Fill.foreColor.RGB = RGB(r, G, b)
            End If
        End If
    Next
    Exit Sub
hexit:     WriteLog "bt_ColorRandom", Err.Number, Err.Description
End Sub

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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAZXSURBVFhH7Zd7TFNnGMbJZp
'@thumb+ aYLEuWLNvUZP6xbE7j5jrnDChCW+gFKlRdNF6hgCiIIFeh9AYUKF4KlLtyERCQOygwLnJVGFIZoiIgEKxcCigXEZUJ7N331YOCHBTc/GfZkzxp0tN+v+c773NOT7X+12JFoWgtyXfa8E2u3U/UYIsffsyJPKBbGH
'@thumb+ FgQ0EM7zPiI+9Ht8S62q2+VPn9kwY31KcNh4aDGVDC18u5V+n5YPCa8PlgjfC+uoqf117kYp0XZ/YF8bV/rlK3TWt6TtEv9MkZU88ijWE0jA2DChY8CWVBuUAvvbdapB5vlMKTBm+YbPLTeKhWpOqudHdmMr/6iF
'@thumb+ jm3dQg2mw+EMR8OB5lDA+CmKCWM176kYIJZZ76aT3Vop7H9V4wWCvSeOiaCJ7d8IG/mv2ht4pfVp9q+zWx3OKkFGxyGkI7fRTKngV+W4BXQcQAzTIcqKOlwOV7YtmFqUGsazaM4EMhLOglgS8kwLSnmvxh8Hdhy+
'@thumb+ Vzh5YTy79ZVc6/rFbLDUfwzueDYy80ADa0yqCr3D2TQLxZnTJazjgqGxl0phcTYEQphqeoF/UZ9tsJDLmuC3UZj1HLHwTPLhyZFxMAFxPaTkBvpUeDMpKyhMDNVbOfnvloOLttAAV4EmEEw6gD/YHkYRZSwrE/vG
'@thumb+ Hili+MXRfBn9eFLf3V/JTMYKsVBG62ojiUpU08qqLVlh6okhjIOmS0+J5Ag5t9QYznY+FGMII6MTMMWQAMxfeDidsIqhTB0zpBy2id8HxdqVQmzwjyd8uIKbSPkfsSyNlKZm5Y08Sjw/1DTGjl0VWN+6gXlbwtAY
'@thumb+ 2u+l7t/tSz3YEGtf1BjKc4DC7oGLoREQF68S4nCejjWo8mdYVbQulFgTQ4O9DvWHJElkPymXuuadHgVZgCLkmhSgqFZAyJLAqtxdIA2qwMoeMgA7oOM6ETvTaZ0R427qUW3LDQk6n4dEnfKUNFX7Bh5UgIY6xcqJ
'@thumb+ /XVyPoQ6e3ua/K/VxJtqePOCHAxyZWkW6XGNGNoZ7ZceCRfgbcLkQAPyMaHBMUA9yjJGPI52obd1oz4C4KgINgtyK3HzTUhMFnpsXcYLDpAL38jhU9sMOVLquwWcUpzPOwkyYGyGzjQjLsk6I63dKjQZBzjoBGgl
'@thumb+ tKxEvj95zigydMnA+tJrCvlM75mYVhMwO87jZ0XIWCPDhiBO37Ntf/ap/KNQ1LsnFNjZwSXUpAgLNzoDONAzjGK8Y5TtarCOwrnWev12ni0SZxCDL4tNvRWLottzxKtrOVMH0rHxq652Q4xp8OE+XGkUJnGo/AKV
'@thumb+ HRa3LEYhmBfaVE1toVt3n0ATwGMjA2Hkm3tQHcsGCE0LzLCrgnq2GrtHTK1CdX7JGmqBDkvDkEPu58PrRGV1f3QwI7Ww1m+hU9NixSeDNyD+qCylynhCvKDuLIrsBW70Iw9SsDI0mx2kyR7MRPD1fjXZLBscV5iX
'@thumb+ AsVi4ncHN1fT/VRW3LJg3Qac2EHp6OSurixzf0rRgx9b2sCYC9LaAKWILiKw7xEVJ+RhQcJ+mBe9oZOJ4aNXk43HczgZurFObGlXd49MHXx4CLqbLSnyix3ulD9Smv58oqX8KnzZVVgZEoP/p4iuKCkKQPuKT2sa
'@thumb+ eLCdT8Uu7VE/cfYWvmPR2g9zADOsw2JRl4FSeYnrg6B45tIi0Bjnfp+A5Zprd7atgtz6yYl3B8daDdPzeXC+ff/bSi6JRPbprTGvAo8NzxPaDLXKfeip8gYflWTJhIi0kDYHP9y4EtKr5nHXlO4pEROao57WgceP
'@thumb+ YOcYFSAvF2Xdujs+6uJX2gH13vXRZbhuOOOvBp0goV17+MFDzTmj4If7vsmBAeLsyNAUn+eXCIPp2KliVv/nwq3amt23WQplJaGsdSfcqKuAEvWv9W+xShK6MCTKX5ca7JYbWo9VlfUihLiWUXp7usZSt2e6YItw
'@thumb+ UqYZumeEVzga/ZBAXYcaoGOF5FwOFH4QeQD16s9o5a7lj4KdM9XWAsKbi3/cQV2H7yKmo82qFfKeBLUWN0L9gWUKkB4x5wJAV1LM/MPVpa4sWd9jdp4y6Pz9meWVbGorxUY0n+bSPhpSEjYe5ztvDiuJHoUh8KWM
'@thumb+ cW5EQw+Vkm6O/T/E89/4a+1eZ9vG6XeCVlv/d363eLV63litHP63uG/kelpfU3qXP3sKE9WKAAAAAASUVORK5CYII=
