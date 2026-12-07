'@id remove-spaces
'@name Remove Spaces
'@desc Remove spaces from the text inside selected shapes.
'@author Xiaowan Briefing
'@icon mso:SheetDelete

Option Explicit
Option Base 0

Public Sub bt_TextDeleteSpace()
    On Error GoTo hexit
    Dim oShp As shape
    Dim oCount As Integer
    Dim x As Long
    Dim y As Long
    Dim shpText As String
    Dim foundText As TextRange
    Dim textLoc As PowerPoint.TextRange
    Dim b As Boolean
    
    If ActiveWindow.Selection.Type = ppSelectionNone Then Exit Sub
    For Each oShp In ActiveWindow.Selection.ShapeRange
        With oShp
            If .HasTextFrame Then
                
                Do
                    ' 删除多余空格
                    Set textLoc = .TextFrame.TextRange.Find("  ") '
                    If Not (textLoc Is Nothing) Then
                        textLoc.Text = ""
                    Else
                        b = True
                    End If
                Loop Until b = True
            End If
        End With
    Next
    Exit Sub
hexit:     WriteLog "bt_TextDeleteSpace", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAVTSURBVFhH7ZZrTJNXGMdJli
'@thumb+ xuWfbB7NO+bNmHJUtciHERoQK9gaLE6TDcSi/aImOD+EEzzTJHMmXsItuCAmPEiYAMt4BMWMLQKRqmMmywrdC+7VtKL29bbi1lSLm0PTvPyymlpXWTxWRL/CVP+j7POe95/n3O7Y17ylOC5Ofnxzc1NbV0dHQ0t7
'@thumb+ W1rdilS5eaGxoamtvb28PiYBDD7zS3tLSsaQe/sbGRfT8Y6+zsbK6rq2vi8/kvk7QhFArFnsXFRRQNj8dDntbi9XqR3+8nXjizs7PkKYTFYkEpKSmbSNoQcrk8Y2pqinQLAaJsNhvx1jI+Po6mp6eJF47D4UALCw
'@thumb+ vEW0ar1fo4HM4bJG0IEDA5OUm6hYABrFYr8dYyNjaG3G438cKx2+1ofn6eeMsMDw/HFuByuUi3ED6fDzEMQ7y1TExMxJwip9OJlpaWiLeMTqeLLcBkMqGZmRm2pEGDBBRFhcVW28jICFuhaG00Ta9MERiMPTAw4M
'@thumb+ OLMLoAPD9sSaF0QYNFo9FowmJBgzmGdwwGA/sc2TY0NITMZvNKDMT09fXFFhBtLmGFw8uxgHUD/ywa8GdgCleDq/kfXoT/SwEzc140H7HSgzxxAYFAQMMM9v/otlm68bODhFd4ogICfp9q5KMDZ/U5b5koMUdlrS
'@thumb+ 67uDjruYqFrGSMJoA2GtELm3mvkbQhHlfAvN1cr96zSed4LwOZCtOQTpTk18q4t129v7RgERboE02A3my5Vp74Ol8jTSl/cIAnI+mXBcC+hf0LZ3/QRkdHkVqtDos54axgmGtU0Y6v9KKkh5aiHUivSEOjCgHS5W
'@thumb+ 11jJ458YONYe4b8MEGIibc08jsGB+0Xe9qMB3ed0Un47ruS7jNA/mrLiUQAAcF7PvVBrcdHEaRcQD/0yvWMyfKtDlb71gUfEQXpiMjroY2L8FLHxd3WhlG6QsEjLOUpok+kvOTPmfLpC57i/KeODmdpA2xnkUIeP
'@thumb+ 0Bk12r+ZQu2VNNiTgeqIYBC9FLtiPjsYKrpi+OnqdEiWY6byuyfpDbfvfGb1/HCQo2krQh1isAznjvkg+q8bOt+pMPdZJUFY2nA6ZEL+MiozQFfh3Ws2VncJ9rJiuD8FH8JkkbAgTAYJFAuWFdxAJEBz88cILhsY
'@thumb+ 4GmbaAY4epoGBdFArRsFzYjtu6oI8eX2wxtyFcLJGXCixCpVLJPsOpBwlXt8NFNWq2IPfDubEZ1R+t+qKMAf1B/hJMBRgI0UmSvfbGb7qnpj02Ne4vEAiifxH19/eztxvshkjD9zgr5MKFC+yuwAcKawYDjdSUwX
'@thumb+ j949LvtbnbjNZDacj5fgZSS3mX1RLecZ1c6IetapAmT9QXZJa+e/TYO1jAiyRtCCwgc25uji1lLPDHZw+2G8RlwaWlpxorzxvyEyfNh9IRJBuS8drqMjc/B+P25W4XUQrhnKt0F6IkyapAXNyzbMJIxGJxyqO+fP
'@thumb+ BXrRJ329ja2nqahNCiz88w331+Dm9Dtwknd+LkD6T8y6cTEjYsj7pMd3bi23q5cObPw5lIKeZeJOE1PFNRUSGvra39sqampmKVfVZZWXkqPj7+FehUUlLyalVV1cnq+nOnbpYfOUkXcBzB5BoZr6cxbdPz7GgR/J
'@thumb+ qVsNNYKPRMlOxCv+duzyXhf4c6d1svU5yB7NjUMv7guR3xL5GmqHRnJe42F6V79XIBcyuL88i+f8udvFQZU7wT2bBRcoHzlijK1opC196EffCeSsL9loTWx11R6lF36W40gk+93v2cvST8j7gnTlVQciHqzU7ikt
'@thumb+ DjczsrYcPNnGRpz/7E/ST0WGhk3GKVlKf4C3zR3MzsNRK8AAAAAElFTkSuQmCC
