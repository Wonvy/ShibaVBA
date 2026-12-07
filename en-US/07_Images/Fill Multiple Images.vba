'@id fill-multiple-images
'@name Fill Multiple Images
'@desc ShibaPPT - Fill Multiple Images
'@author Xiaowan Briefing
'@icon mso:PictureFillCrop

Option Explicit
Option Base 0

Sub bt_PictureFillCrop()
    On Error GoTo hexit
    SelectShapeFillCrop True
    Exit Sub
hexit: WriteLog "bt_PictureFillCrop", Err.Number, Err.Description
End Sub

Sub SelectShapeFillCrop(ac As Boolean) ' True 填充 False 适合
    On Error Resume Next
    Dim oShp As shape
    Dim oSld As slide
    If ActiveWindow.Selection.Type = ppSelectionNone Then Exit Sub
    
    Set oSld = ActiveWindow.Selection.SlideRange(1)
    
    For Each oShp In ActiveWindow.Selection.ShapeRange
        oShp.Tags.add "Fill", "Y"
    Next
    
    ActiveWindow.Selection.Unselect
    
    For Each oShp In oSld.Shapes
        With oShp
            If .Tags("Fill") = "Y" Then
                .Select
                If ac = True Then
                    Application.CommandBars.ExecuteMso "PictureFillCrop"
                Else
                    Application.CommandBars.ExecuteMso "PictureFitCrop"
                End If
            End If
        End With
    Next
    
    For Each oShp In oSld.Shapes
        With oShp
            If .Tags("Fill") = "Y" Then
                .Select msoFalse
                .Tags.Delete ("Fill")
            End If
        End With
    Next
    Exit Sub
hexit: WriteLog "SelectShapeFillCrop", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAANVSURBVFhH7Zb9T1JRGMdP/1
'@thumb+ e5yqyW1VLnD1ZbW1tr9YPp1CzTErLWG3OplZk2czXcWrV58aUyQUABqzF2JYmUyjAQ7uH9RQR6Oud6EQg03zZ/4bN92b3nPvd8v+c5996BcuTIQdixrert7VWrVKpJuVzOJmS321mPx7N2eb3sb3aAnZZVsdMDdU
'@thumb+ kxVeyc4Q3r9frY2dlZdmRkZNmDenZ1dY0hn88Xhi1g0dQNoYnrEPp0O6mJJogYO4WKTDiOW0AWi4UTzjdMLOQCh6oJHKON4FCKk6Lno2KIBhxCZToGgwGjubm5TQf4Ew0Dp2uBeXl9WoB5RQNwGgnEIwGhMh2z2Y
'@thumb+ wRxnjTASihXxqwf6hdCkFWTs3twxch8EMhVGRis9kwmpqa2pIAlOCsGjhtM796unLe/E9cuJqJRqPByO/3rymAVPENzj9SQwszCe5ARBjNJL4YhFiQ7Hk8JIysjMvlwshkMv03QPvgF9h9mYH8KzLYVdsHlU/GAf
'@thumb+ sWhKvZCUeFg1XQarUYOZ3OFQNEY3G438fCnjoGCkWDcEQ8xGsPCUNDuPyZIRYWY9Amm4STkhEQSz+DO0tNAqvVihF5ELIGoBPdeqnnV55qnhqi4p9OeIMRuPr8I+SRLhXU90PepT640DEGdnf27ZiZmcGI/GQECJ
'@thumb+ D+XXvxiTc/LEo3TlWiEz5ibHMFofzxWMY9tHtn25Tw0+EXZk+i1+sx/RKmBXAHFqC2W7c0UYrZSqJ1dNVP35t4s0ONmd3aWyeDU81y+Gr1CC5LkE8ARkajcTmAwxOGio5xftJ/J1lN9OG8/EwHktcGPkC2ELSm7M
'@thumb+ 4wGFI+vGq1GiOv18uPWLkAnHuoWrc5FW15QUM/v22SN9lDHCXaVy+D4hvvQGua5wNwTid5C2xWzuaJwOn7CtKq9ZsnREPsJyHodqzUCRqCBqXHumk3WMxTGL3TsNzZdh3sJS1KLd6I1tIJqgNXB6D0rhLEnYMYXX
'@thumb+ gwHD10SwMl98ag5G5SxRsQva+IqPCmEppemaD17XcolYxD0Z30uanXsXs6KBW9iqET5WJpWW1rf1l1M5PQwZoepqCml0i6IeVXS5md5T3MjR45U9k6xORVvmAKa7qZ4ykeZTWt/WeqRFLyryhHjhzbCUJ/AVj0Ut
'@thumb+ l9SSVrAAAAAElFTkSuQmCC
