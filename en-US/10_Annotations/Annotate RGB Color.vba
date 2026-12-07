'@id annotate-rgb-color
'@name Annotate RGB Color
'@desc Annotates the RGB color value of each selected shape inside its text frame.
'@author Xiaowan Briefing
'@icon mso:FontColorMoreColorsDialog

Option Explicit
Option Base 0

Private Type HSL
    h As Double    ' Range 0 - 1
    s As Double    ' Range 0 - 1
    l As Double    ' Range 0 - 1
End Type

Sub bt_Mark_RGB()
    On Error GoTo hexit
    Dim oSld As slide
    Dim oShp As shape
    Dim oHSL As HSL
    
    For Each oShp In ActiveWindow.Selection.ShapeRange
        With oShp
            If .HasTextFrame Then
                With .TextFrame.TextRange
                    oHSL = RGBtoHSL(oShp.Fill.foreColor.RGB)
                    .Text = Format(oHSL.h * 360, "0.000") & "," & oHSL.s & "," & oHSL.l
                End With
            End If
        End With
    Next
    Exit Sub
hexit:     WriteLog "bt_Mark_RGB", Err.Number, Err.Description
End Sub

Public Function RGBtoHSL(ByVal RGB As Long) As HSL
    Dim r As Double    ' Range 0 - 1
    Dim G As Double    ' Range 0 - 1
    Dim b As Double    ' Range 0 - 1
    Dim RGB_Max As Double
    Dim RGB_Min As Double
    Dim RGB_Diff As Double
    Dim HexString As String
    HexString = right$(String$(7, "0") & Hex$(RGB), 8)
    r = CDbl("&H" & Mid$(HexString, 7, 2)) / 255
    G = CDbl("&H" & Mid$(HexString, 5, 2)) / 255
    b = CDbl("&H" & Mid$(HexString, 3, 2)) / 255
    RGB_Max = r
    If G > RGB_Max Then RGB_Max = G
    If b > RGB_Max Then RGB_Max = b
    RGB_Min = r
    If G < RGB_Min Then RGB_Min = G
    If b < RGB_Min Then RGB_Min = b
    RGB_Diff = RGB_Max - RGB_Min
    With RGBtoHSL
        .l = (RGB_Max + RGB_Min) / 2
        If RGB_Diff = 0 Then
            .s = 0
            .h = 0
        Else
            Select Case RGB_Max
                Case r: .h = (1 / 6) * (G - b) / RGB_Diff - (b > G)
                Case G: .h = (1 / 6) * (b - r) / RGB_Diff + (1 / 3)
                Case b: .h = (1 / 6) * (r - G) / RGB_Diff + (2 / 3)
            End Select
            Select Case .l
                Case Is < 0.5: .s = RGB_Diff / (2 * .l)
                Case Else: .s = RGB_Diff / (2 - (2 * .l))
            End Select
        End If
    End With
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
