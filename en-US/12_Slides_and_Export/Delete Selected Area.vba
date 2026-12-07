'@id delete-selected-area
'@name Delete Selected Area
'@desc Deletes shapes across slides that fall within the bounding area of the selected shape.
'@author Xiaowan Briefing
'@icon mso:IconsOnly

Option Explicit
Option Base 0

Public Sub bt_DeleteSameRectangle()
    On Error GoTo hexit
    Dim oSld As slide
    Dim oShp As shape
    Dim i As Integer
    Dim oCount As Integer
    Dim oleft, oTop, oRight, oBottom As Double
    Dim oSldID As Integer
    If ActiveWindow.Selection.Type = ppSelectionNone Then Exit Sub
    
    
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then
        Exit Sub
    End If
    
    With ActiveWindow.Selection.ShapeRange(1)
        oleft = .left
        oTop = .top
        oRight = .left + .width
        oBottom = .top + .height
    End With
    
    oSldID = ActiveWindow.Selection.SlideRange(1).SlideID
    
    For Each oSld In ActivePresentation.Slides
        If oSld.SlideID = oSldID Then
        Else
            For i = oSld.Shapes.count To 1 Step -1
                With oSld.Shapes(i)
                    If .left >= oleft And .left + .width <= oRight And .top >= oTop And .top + .height <= oBottom Then
                        With oSld.Shapes.AddShape(msoShapeRectangle, .left, .top, .width, .height)
                            .Fill.Visible = msoTrue
                            .Fill.transparency = 0.8
                            .Fill.foreColor.RGB = RGB(255, 0, 0)
                            .line.Visible = msoTrue
                            .line.foreColor.RGB = RGB(255, 0, 0)
                            .line.Weight = 1
                            .TextFrame.TextRange.Text = .name
                            .TextFrame.TextRange.Font.size = .height / 4
                            .TextFrame.TextRange.Font.Color = RGB(255, 0, 0)
                            
                        End With
                    End If
                End With
            Next
        End If
    Next
    Exit Sub
hexit:     WriteLog "bt_DeleteSameRectangle", Err.Number, Err.Description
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
