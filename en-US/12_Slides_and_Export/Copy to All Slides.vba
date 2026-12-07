'@id copy-to-all-slides
'@name Copy to All Slides
'@desc Copies the selected shapes to the same position on all slides in the presentation.
'@author Xiaowan Briefing
'@icon mso:IconsOnly

Option Explicit
Option Base 0

Public Sub bt_PasteToAllSlide()
    On Error GoTo hexit
    Dim oSld As slide
    Dim oSldID As Integer
    Dim oShp As shape
    Dim oTop As Double, oleft As Double
    
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then Exit Sub
    
    oSldID = ActiveWindow.Selection.SlideRange(1).SlideID
    With ActiveWindow.Selection.ShapeRange
        .Copy
        oleft = .left
        oTop = .top
    End With
    
    
    DoEvents
    
    For Each oSld In ActivePresentation.Slides
        If oSld.SlideID = oSldID Then
        Else
            With oSld.Shapes.Paste
                .left = oleft
                .top = oTop
            End With
        End If
    Next
    Exit Sub
hexit:
    MsgBox "Please press Ctrl+C to copy elements first."
    WriteLog "bt_PasteToAllSlide", Err.Number, Err.Description
End Sub

Private Sub WriteLog(ByVal errName As String, Optional ByVal ErrNumber As Long = 0, Optional ByVal ErrDescription As String = "")
    If ErrNumber = 0 And Err.Number <> 0 Then
        ErrNumber = Err.Number
        If ErrDescription = "" Then ErrDescription = Err.Description
    End If
    If ErrNumber <> 0 Then
        Debug.Print "[ShibaVBA] " & errName & " (" & ErrNumber & "): " & ErrDescription
    End If
End Sub

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAKcSURBVFhH7Ze5jtpQFIZdpq
'@thumb+ KhQUiTjoIiyih5FJ5g2kgMvAGvgRBikWYGDfvWILEU0CC2DlGxaIYCUbCMWQKIE/83duQxtiEFZCLxS0f2lc/V+Xx87znX3IeQzWb74XA4woI92O32s5rT6Qzd3d35rFbrZzE8xwkP4q+vrzSbzWgymZzV3t7eyO
'@thumb+ fzkclk+iaGZwAPPM/TpRQKhXiDwfBVDP8bAHTQy8sLFQoFKpVKqoZnlUqF5MCdTofy+byqPwzParUa7XY75v/4+KgNgAACITWbTTZJbvV6nV09Hg8NBgPmD0UiEcpkMtRoNFTnlMtl8nq9f6B1AUDcarXYvZYQrN
'@thumb+ vtiiOiVCpFw+FQHB0Kbx6NRmk+n7PxUQCQ6wkBe72eODocK7VYLFiWrgD/DwBWrp7UAPr9vjg61HK5PB2gWCwezUAymXy3CxKJxFGA5+fn0wBQZLDPsdXwZkpDMLfb/W7bASgYDFI6nVadEw6Hye/3MxBIF4AXig
'@thumb+ WKDFKsZQi+3W6ZP4S5an5yG41GtN/vmb8uwCX0sQHQWPDN1L4lDGsAVzlwtVplq1zpK1ksFqNcLkebzYb56wKgc2WzWdV1gJWOKxYcrpIQHItXa0673aZAIMDOApAuAOrAKc1IDoC3RBvXEt782oyuAH8FgKOVnl
'@thumb+ BylQDyI5pS6/X69EWIMyHOcKvVipGrGeqEvBnF43G21dTmoP6Px2N6eno6DQDpxwESxEib0tDV0FhQ2yWhyGCfa80RArKDLjIBqQJMp1P2EAdIXmhIoNUyqatJwj5HkVHzlUwKDh0A3N/fh5C+S0nIxk8B4FYMz3
'@thumb+ H4VxPK6xp/LKA7pwmfcOFyucYWi+WLGJ7j8KN4c3PzHWk5txmNxlsEN5vNn8Tw/1Ic9wsuhrpQ+w12tgAAAABJRU5ErkJggg==
