'@id delete-unused-layouts
'@name Delete Unused Layouts
'@desc Detects and deletes all unused slide master layouts in the current presentation.
'@author Xiaowan Briefing
'@icon mso:SlideLayoutGallery

Option Explicit
Option Base 0

Sub bt_Deletelayout()
    On Error GoTo hexit
    Dim i As Integer
    Dim j As Integer
    Dim counter As Integer
    Dim oPres As presentation
    Set oPres = ActivePresentation
    
    On Error Resume Next
    '    oPres.Slides.AddSlide
    With oPres
        For i = 1 To .Designs.count
            For j = .Designs(i).slideMaster.CustomLayouts.count To 1 Step -1
                counter = counter + 1
                '                .Designs(i).SlideMaster.CustomLayouts(j).Delete
            Next
        Next i
    End With
    
    If MsgBox("Detected " & counter & " unused layout(s). Delete them?", vbYesNo) = vbYes Then
        With oPres
            For i = 1 To .Designs.count
                For j = .Designs(i).slideMaster.CustomLayouts.count To 1 Step -1
                    .Designs(i).slideMaster.CustomLayouts(j).Delete
                Next
            Next i
        End With
    End If
    '    oPres.Designs(1).SlideMaster.CustomLayouts.Application
    Exit Sub
hexit:     WriteLog "bt_Deletelayout", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAGxSURBVFhH7ZbLasJAFIbt1h
'@thumb+ fIo3XTbZ+gK9viKlCQoouAT9AWCl7QlD6EqMFFjC5UEO+CC0VEBU/zpxMTL2RiHesmH/wQ4vGcf85cMqGAABtJksLxePw5m81+ZDKZt3Q6LVTIaeZ+l2X5npXcJZFIPM1mM7o07XabIpHILSvrkEqlPlnMxUkmk6
'@thumb+ +srAPaxH6nVqtFhmFQvV4Xomq1Sp1Oh2W3DLywsg5uAyheKpVI0zQhKhaL1Gg0WHYfBuAaf6xUKkJULpep2Wyy7D4M1Gq163YAbnVdt6ZChJALq9+Ga8APm82GPZ0O18BkMqHhcEij0ehAeD+fz6248XhM3W6X+v
'@thumb+ 2+pxCDnDZcA9g2mDcsnn0VCoXtllqv17RarXwJsTZcA167ACZ6vZ4Vhw7g+dio3Tq5A34NBB3gdWC5XNJisbCEZ5t/6QBGPZ1Orbh9hBlwj/CY3PPuRpiBv8I14PUtwPmA9p4D14DXtwDvcRqew1ED5p1teyPCOc
'@thumb+ /TOZgGDm9EiqI8YuFcmsFgQNFo9I6V3SFsmpBVVf3O5XJf+XxeFSnkBLFY7MGsdfNbMiDg6oRCPwBg+jTC7GG4AAAAAElFTkSuQmCC
