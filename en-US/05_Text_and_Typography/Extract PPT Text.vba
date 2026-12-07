'@id extract-ppt-text
'@name Extract PPT Text
'@desc Extract all text from the current PPT presentation and save it to a text file.
'@author Xiaowan Briefing
'@icon mso:MergeToWord

Option Explicit
Option Base 0

Public Sub bt_GetPPTText()
    On Error GoTo hexit
    Dim oPres As presentation
    Dim oSlides As Slides
    Dim oSld As slide
    Dim oShp As shape
    Dim iFile As Integer
    iFile = FreeFile
    Dim PathSep As String
    Dim fileNum As Integer
    Dim sTempString As String
    Dim fd As fileDialog
    Dim saveAsFilePath As String

    #If Mac Then
        PathSep = ":"
    #Else
        PathSep = "\"
    #End If

    Set oPres = ActivePresentation
    Set oSlides = oPres.Slides
    
    fileNum = FreeFile
    
    Open oPres.path & PathSep & "PPT_Text.txt" For Output As fileNum
    
    For Each oSld In oSlides
        Print #iFile, "Slide:" & vbTab & CStr(oSld.SlideNumber)
        
        For Each oShp In oSld.Shapes
            
            If oShp.HasTextFrame And oShp.TextFrame.HasText Then
                If oShp.Type = msoPlaceholder Then
                    Select Case oShp.PlaceholderFormat.Type
                        Case Is = ppPlaceholderTitle, ppPlaceholderCenterTitle
                            Print #iFile, "Title:" & vbTab & oShp.TextFrame.TextRange
                        Case Is = ppPlaceholderBody
                            Print #iFile, "Body:" & vbTab & oShp.TextFrame.TextRange
                        Case Is = ppPlaceholderSubtitle
                            Print #iFile, "SubTitle:" & vbTab & oShp.TextFrame.TextRange
                        Case Else
                            Print #iFile, "Other Placeholder:" & vbTab & oShp.TextFrame.TextRange
                    End Select
                Else
                    Print #iFile, vbTab & oShp.TextFrame.TextRange
                End If
            Else
                If oShp.Type = msoGroup Then
                    sTempString = TextFromGroupShape(oShp)
                    If Len(sTempString) > 0 Then
                        Print #iFile, sTempString
                    End If
                End If
            End If
        Next oShp
    Next oSld
    Close #iFile
    Exit Sub
hexit:     WriteLog "bt_GetPPTText", Err.Number, Err.Description
End Sub

Function TextFromGroupShape(oSh As shape) As String
    Dim oGpSh As shape
    Dim sTempText As String
    If oSh.Type = msoGroup Then
        For Each oGpSh In oSh.GroupItems
            With oGpSh
                If .Type = msoGroup Then
                    sTempText = sTempText & TextFromGroupShape(oGpSh)
                Else
                    If .HasTextFrame Then
                        If .TextFrame.HasText Then
                            sTempText = sTempText & "(Gp:) " & .TextFrame.TextRange.Text & vbCrLf
                        End If
                    End If
                End If
            End With
        Next
    End If
    TextFromGroupShape = sTempText
NormalExit:
    Exit Function
ErrorHandler:
    Resume Next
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAbsSURBVFhHzVVpUFNXFE5nuj
'@thumb+ rTP/6xVaxCQCW4DK1WEcXBZQSSyBYWRVxQVBStWkGDgsYEKBQwCTEhhCUIBo24QkRUWtKKsm8SAVEiOizRgBCXgKKn9z0eSoQgrfzoN/NN7jv33nO+nHPeeaT/BaytrT93c3Mz9fLyMnNxcRkTMhgMMo1Gm0yEGB
'@thumb+ lY8AMHDnSFhYXpDx06NCZksVg9QUFBKuT+y/4oIwBTiy71RUREAJvNHhNGRUVBSEiIGrn/uAAs9UwmU48yAAcPHhxCJG5YO0ZjeygDEBwc3Ijcf1wAVrPIyEj98ePHgcfjGZDL5UJsbOwQ+wCN7SUkJACHwxmdAB
'@thumb+ MTE7OKigp9X18fvH79+h2x55cvX8KDBw/w9eC9ATY3N0Nvb+8QO3a+sLBw9AJqamr0YAQajYZYDcXjx4+J1VCUlJQ0Iff/TsDbt2/fIGjRv9BgfPHihaapqQlfD0e1Wq1BGRhu77FSqbxJhBgZZDLZrKCgQN/d3Q
'@thumb+ 2oFMrw8HC2RCJJE4vFUlRLqUAgkGLr4WhsLzExMY3P5yYK+Nz98fG8YD6fzwwICLAjQhoCy0BpaakeqQb0eykrK6tscM2N1R/jSHsok3gpBoAamkeENAQmoLq6Gi9BbW2tIjc3txi/8YmIOFMFG3lKYJ+uwp8lYl
'@thumb+ EkEdIQg3vgzp07CoRPFoB6CTbzlTBv73nYwFXiNqMCBvdAfn7+mGQAE+DHK4Afd5+FdXEFuG3EDAz0QFlZ2ZhlQKhQQXBqEQhyVLhNLBpBwOAeGAsBw0EgFP73HsCy09PTg089Y8TOfAhsriB2o7fljVD4CT3w9O
'@thumb+ lTaGlpgdbWVgO2tbWBDt3r6tRCd+eTVyjYI3S8tPdV35Xmti657IpKFhSXzVar71dmZsoSiZCGGE0P6HQ6fOw+efLkHTs6OpBN86ZNo1XUNXeJ03NVYn+OQmLjJ80wdRbk/+DEbTShCru+tTlSITslj2RxOAEo3G
'@thumb+ eD2I/R9AAaydDZ2YlnYoBdXV3QodVq53uwwr+jiu9OdRE+J7sngqV3KlC8ED3QmpEAszyFr5ZvkZQ7BUrLnPek36b/cqLWMTCjdo63KAIXMGnSJHJdXR0eqKGh4XpOTs6omxClvN3Bn5cxY00GzPRJgZmrk8HKKx
'@thumb+ EFFwOFIQJTOh+WB6SDVtcHOvQXuxH1qFX0aEhSd5/uxgVQKJTJcrlchb4D96VSaRLqgwrC/0eBBHTQA+LTyB4pQHYXg5W3BKbQBTDdLQHMnQWAygDz1kqAefxPOCRSwp5j1yC/RI3fdQ0604kLGISvEL/Ikp8ubn
'@thumb+ 7QpLvbUP8CvRV9xlhfX9/XUKdqXbQmQrp051nYwFaAtW8KhKcUwuLNaeB3NBuOiAtgLhKQrqiBU3kqkGZXQ01j/+fddV9WB2nmCp9x1msPk79ftmN8vwYSyc5tu6OdyxZXaxv7xT9bTJhqa2traYQUu/mW5uMX7g
'@thumb+ /1+60AlBUPwTPkPO58b9xVOJl7G1IuVqJSCIF/qhSEWeUQd7IYimtb8DO4gAXrI1a6RBb0Lv01Lb0/PJDs958NpHLydU6svNoZa7lW/XbjMFlxdN+iHechr6gJjmWWwMP2bki6UAlXi5tgE+sSWHmIIPrELYhFwT
'@thumb+ koOzeqsDeVEGDjH2PjHnMTnMJyigh/OBxDL+xxi74BtKNXWhdsip1HmIeFmQMn2MpXBqeu1UFDcwdESm9CZX07lKhaYJ5vEt4DqSj16ZdvQ9LFKqhqaH8vYKbP7+McQy/WMOKKgRqWHW0XKHaw35Xi6BB6iUY9rC
'@thumb+ hlxJUA9UhOy5LtYlsi3hCYO3GCTT1PQLy8HHTPe8B+20lo0z6DUiRgsiNqQl8JRKXdhJiMIggT/4VK1fxeAAYbf+5cOiu3EsuEe8wtwMRggensPKCxLoMnrxwcQs5VTpzv/jV+4QNgAqx8M8Fhtxy2R+XBNDcRMA
'@thumb+ V/wI6oXJiM3oIF65NBIC+DhHMVcExWjDLTaigAgzXN/5sl2xNWrtgn80GB11EPZ/tSjyjKGbFFmAjtkp2SlcTRIcAEWPvJYbqnBMxcRfgcmEITgCmND+Yu8bB4UypcLrwH14rVkHOjER5pdLgAt+CsZ4SLoXBgnv
'@thumb+ dzjf67ZxX7aofN5jh7wjwszJ3CQ3/amgNzNmTCbN90NIxSgOKJhhEaRObO8bBwYypkXm+Es0o1Ttn1e5B8uRGWbDlRT7gwxLJ9ssBVnGtYA7Yv2sJdSpiNwtTh8CyKZwJ7BkNwjuKVWG3pIXpu5Z2MhEhhtk8GWK
'@thumb+ yK6yRN27aWZBHoTZq+YzVp+i7E3WvG2zItCReGsPH73WrhVv5sC6etEwnTqDFhwopxptSj5ub0KKoFPYaJvgfnLOjRucT2ByCR/gGfULadU/fQjAAAAABJRU5ErkJggg==
