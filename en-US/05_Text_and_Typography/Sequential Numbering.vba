'@id sequential-numbering
'@name Sequential Numbering
'@desc Apply sequential numbering to selected text shapes in selection order.
'@author Xiaowan Briefing
'@icon mso:ShapeSheetShowValues

Option Explicit
Option Base 0

Sub bt_ShapeTextOrder()
    On Error GoTo hexit
    Dim oShp As shape
    Dim oCount As Integer
    Dim oShpR As ShapeRange
    Dim i As Integer
    Dim n As Integer
    
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then Exit Sub
    oCount = ActiveWindow.Selection.ShapeRange.count
    
    n = 1

    For i = 1 To oCount
        Set oShp = ActiveWindow.Selection.ShapeRange(i)
        With oShp
            Select Case .Type
                Case 1, 5
                    If .HasTextFrame Then
                        .TextFrame.TextRange.Text = n
                        n = n + 1
                    End If
                Case 66
                        With .TextFrame.TextRange
                            '.Font.Size = oShp.height * 0.6
                            .Font.Color.RGB = RGB(255, 255, 255)
                            '.Font.name = "微软雅黑"
                            '.Font.NameFarEast = "微软雅黑"
                        End With
                        With .TextFrame
                            .MarginBottom = 0
                            .MarginTop = 0
                            .MarginRight = 0
                            .MarginLeft = 0
                            '                        .AutoSize = ppAutoSizeShapeToFitText    ' 根据文字调整形状大小
                            '                        .WordWrap = msoFalse   ' 形状中的文字自动换行
                        End With
                        With .TextFrame.TextRange.ParagraphFormat
                            .LineRuleWithin = msoTrue
                            .SpaceWithin = 1
                            .LineRuleBefore = msoFalse
                            .SpaceBefore = 0
                            .LineRuleAfter = msoFalse
                            .SpaceAfter = 0
                            .Alignment = ppAlignCenter
                        End With

                
                    
            End Select
            
        End With
    Next
    Exit Sub
hexit:     WriteLog "bt_ShapeTextOrder", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAMUSURBVFhH7ZbLSxtRFMaFQr
'@thumb+ svducq7l35H7gTMYggupEo4s6FWBJwJYTYRFrRLBRBKEo0UDEREwOK+Nb4QPGB4itL4/ud2Pj8es/xjmNsqqF1iov84DDcc2fmfPeec89MUoI3Q1pa2iedTpeanJys08pSUlJECF1qenr6RxlWpbGx8fvy8nJkfn
'@thumb+ 7+p5a2tLQUsVgsZhlWpaury4n/RFNTk02GVens7HTIec1paGj4IsOqJAQ8FnB0dIS1tTWMj4/j4uJCelVEMcHtdqO/vx/7+/vSq3J9fY2RkRE4nU6Mjo7i8vJSztzzrIDT01NMTU2hvLwcRUVFODw85IeISCSCur
'@thumb+ o65OXlITc3F1lZWSgtLcXc3Jy8Azg/P0dzczPMZjNMJhNycnJQXV3NfoVnBdzd3fFNolJRXFyM4+NjHhNerxc2mw2rq6vY2tqCx+NBfn4+i1B2YmBggBegIE4XC/X5fNITZw04HA6UlJQ8CKBU9PT04ObmhscKLp
'@thumb+ cLmZmZnC5ie3ubrwq0coPBwEIU4hLQ1tYWJYDySil4yuLiIqeD6iIWgUAAlZWVUbXyVwL+BBViWVkZwuGw9KgcHBzAbrf/Ju5VBVitVnR3d8vRPbe3t5ienuYi1Ov1XDd7e3ty9hUF+P1+1NTU4OrqSnruoUKm3G
'@thumb+ 9ubvKJoCKk+0gY8SoCdnZ2+EjS9SVqa2tRUFDwsAv/LODs7IxXRgUWD7RTJCAYDPI4LgHt7e0xBVBX6+jo4O19DImK1TWJ4eFhGI3Gh1TFJUDpA49fSi8QD/PqV1ZWuLoXFhYwODiIlpYWhEIhiH+KqLRQZ6VOOD
'@thumb+ Y2Jj0vCKAg6+vrrJjaaG9vL05OTlgIFRI1HTr3VN3Z2dlsGRkZvCvUpCoqKlBYWAjxg8ONq7W1NSo48awAOs90hOgjQt2Nto/aLq1uaGiIfRMTE3xVjO6lDxixu7vLH6K+vj7Mzs7yc0+JKwVakhAQU4D4wfgh5z
'@thumb+ VHFOhXGValvr7+myiagGgaG1rZ5OTkxszMTKCqquqzDBvFO2EfhL3X2CgGxUrwFkhK+gUYyG0nSZfmOQAAAABJRU5ErkJggg==
