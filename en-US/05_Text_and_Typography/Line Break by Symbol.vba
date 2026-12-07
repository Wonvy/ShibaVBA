'@id line-break-by-symbol
'@name Line Break by Symbol
'@desc Insert line breaks at the selected symbol across text.
'@author Xiaowan Briefing
'@icon mso:TextFromFileInsert

Option Explicit
Option Base 0

Public Sub bt_TextSelectWorkNewLine()
    On Error GoTo hexit
    Dim oTrg As TextRange
    Dim oTRgC As TextRange
    Dim oCount As Integer
    Dim shpText As String
    Dim foundText As TextRange
    Dim textLoc As PowerPoint.TextRange
    Dim b As Boolean
    Dim i As Integer
    Dim oText As String
    If ActiveWindow.Selection.Type <> ppSelectionText Then Exit Sub
    oText = ActiveWindow.Selection.TextRange.Text
    If Len(oText) <> 1 Then
        MsgBox "Please select a single symbol"
        Exit Sub
    End If
    Set oTrg = ActiveWindow.Selection.ShapeRange(1).TextFrame.TextRange
    oCount = oTrg.Characters.count
    For i = oCount To 1 Step -1
        If oTrg.Characters(i).Text = oText Then
            oTrg.Characters(i) = oText & Chr(13)
        End If
    Next
    Exit Sub
hexit:     WriteLog "bt_TextSelectWorkNewLine", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAL+SURBVFhH7VZBTxpREDZN26
'@thumb+ SHHpp40x4qN+PFv9Vr715MSNM0jWmCgjHRUIvIClmttjapaGPFCGqAQqmCtanA7kKUdQVWrDCdtzyMZXVhV2h76Jd8eUDefvMxM2/fdPyT6O/vv93X1/eou7u7p7OzsyHJPpPJ1EMfvzlIcJZlxXA4LAeDwYYMhU
'@thumb+ Ky1+uVBwYGzFTiZujq6jJFo9Fz0IFMJgP4DExMTDynMsZBUkr+GdVuCvF4HHK5HBQKBbDZbC+olDEYNZBMJpXP+XwexsbGXlI5/SAliEQiilizuGyAgGRifHzcinK3qqr6cH95eXlNFMVNZKBGTLFfluXvNMZvIA
'@thumb+ YEQaDfqiiXy+B2u+14qu5RXTUGBwcfz8/PO3DjZI0zMzOvp6amXA6HgyErodPpdA0PDzuRTyuVyhmNcQFiwOfzKWuN+/v7EIvFwGw2W2g4NRiGYalGQ0iSBBaLxYEGivSnC5RKJaUEqVRKWWvMZrOwuLh4gKHuVi
'@thumb+ PWwePxTBIBqXgGxwUkWeso4u/F0jnwPA9Wq/UVGtDVoH6/P46hrjYwy3omy7hpJZyGD8EkLIVSKr7fPoDIDxFrzIPNgIH19fXrDZCa030NwXGcoQxoGiAlqOCmPU6CePoYEldwNyUCn5MNl0DTAEtL4PsqwKcoB2
'@thumb+ tfeBU/fk7DTuq4WgJbiw0wTPMlSLejBCQDpATbe1kI7GZgM55VcWNHgG/CCQg81/omZGkPkPrvJEWl3vWMHeSAOypiD7QhA8zfPgW1EvhiPKxiE5JGrOeK0oSS0oRtOIbVDBydlODw5BRXNQ+lU8jLP9tTAje+CO
'@thumb+ i+hiD3/MjIyJV3gRY0DeBN9QRvw3dzc3NvLtPlci3gDfh2enp6ocbR0dHZoaGhZ2hAdRtqQdPANXiAN9gqvvk2sPEuiHPfGmYhQXWbhm4DZCQjA2arYMiA3plQC/8N6DZApmIyy7UKOBElUbZ5A729vQ/xGEYDgU
'@thumb+ CCuL8Jt7a2Ena7fQll71TVmwdx3CrqDv6H0NHxCyzrKUtnR4z/AAAAAElFTkSuQmCC
