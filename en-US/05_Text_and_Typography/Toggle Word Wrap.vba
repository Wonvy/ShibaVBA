'@id toggle-word-wrap
'@name Toggle Word Wrap
'@desc Toggle word wrap on or off for selected text shapes.
'@author Xiaowan Briefing
'@icon mso:LineSpacingGalleryPowerPoint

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

Sub bt_WordWrap()
    On Error GoTo hexit
    Dim oShp  As shape
    Dim sWidth, sHeight As Double
    Dim oWordWrap As Boolean
    
    Dim oShift As Boolean
    Dim oCtrl As Boolean
    Dim oAlt As Boolean
    If isShiftPressed Then oShift = True
    If isCtrlPressed Then oCtrl = True
    If IsAltPressed Then oAlt = True
    
    If ActiveWindow.Selection.Type = ppSelectionNone Then Exit Sub
    If ActiveWindow.Selection.Type = ppSelectionSlides Then Exit Sub
    
    With ActivePresentation.PageSetup
        sWidth = .slideWidth
        sHeight = .slideHeight
    End With
    
    For Each oShp In ActiveWindow.Selection.ShapeRange
        With oShp
            If .HasTextFrame Then
                oWordWrap = .TextFrame.WordWrap
                If oWordWrap = True Then ' 段落文本
                    .TextFrame.WordWrap = msoFalse
                    If .width > sWidth Then .width = sWidth
                Else
                    .TextFrame.WordWrap = msoTrue
                    'If .top < 0 Then .top = 0
                    'If .left < 0 Then .left = 0
                    If .left >= 0 And .left <= sWidth Then
                        If .left + .width > sWidth Then .width = sWidth - .left
                    Else
                        If .width > sWidth Then .width = sWidth
                    End If
                    
                    'If .top + .Height > sHeight Then .Height = sHeight - .top
                    
                End If
            End If
        End With
    Next
    Exit Sub
hexit:     WriteLog "bt_WordWrap", Err.Number, Err.Description
End Sub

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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAQZSURBVFhHYyAAuKA0/YFVcm
'@thumb+ +0W+nyRToeybpQIfoBk5imcK+6LY+Duo78d6tYtVvZKVoTKkV7YB7bFga0/GFA+4H/fi27/we07//vVr5qF10cYQKx/FFAx4H/vs07//s27UBxhKpLrAZUKfUBxOebHwV2HARb6tsEdUDzrv/+rXv/B7RBHKHll0
'@thumb+ uTkGB3Klx4OLjnONhy78bt13wbd7wFWezTtOOOd8PWp6BQCOw6/N86ua8GqoeqgMO5cP7lkL5TQMu3nXEoWujmUbP+VGj/qf+u5Su63KvWxPs07vgA4gNzRxdUD1UBp1PhgqtA39/yqt1gBhJwzp9/JmzS+f8WSd
'@thumb+ 2NIL5nzYY8v9Y9v2xSJoAd4ODgkObl5dXq7u5eTwr28PBodHFxqZKTkxMHmQMF/Dz2ObPmu1VvdIcKsDkVLDgXNuncf6uU3jaoGKNH9bpGq7RJJSCOlZVVENDALFdX1zRSsJubWwbQ8UmSkpJCYFMhwJbZOLxZBs
'@thumb+ oBAQ4sDmDQsM/iNoiol4RyaQqwOgAJMNna2noBgzMOiKOJwcDoire2traH6icIgIly4aXI6Vf/W6f2dULFkAELMBgLfX19JwAN7iYG+/j4TLSzs0uE6icIOGwzpx7za939yyymGZwI6Q0YJY3d1RQtAkyFNGwloG
'@thumb+ LIgFFfX18TGA2mwMRoTAy2sbExAtHAUDCxsLAwlJCQ4ISaRRZgBUZBk6en5wogXkgKBkbHEmA2nC0vLy8HNQsrYNYPKUuwTu6t1/bItIOK0RVwOubNuxU14/p/y6SeXqgYClBUVOTV0dERABYoRGFNTU1BcXFxoh
'@thumb+ s4HE75C86HTT6PKxuyAuO/HRic64BZbDkxGBj8G4F6wIUYMYBQOcBgbGwsbGBgIGloaChBDNbT05MChRhUOxqQkWG3Tp7gYuhTD0uZWB1glzddxTSpywLKpSrgccyft9+rfks1lM/sVDAP4oCkbrAD7LOmiHvWbd
'@thumb+ 4GrAtawXx7+xpgsC4C1gezScFAPfOcnZ2nKikpIRf9wJKvYMEV/9Z93z3rNmUB+ZwuRYtOghwArP3qFD1yeIEtpSVB3ceA7YEJ4JIRlJcdgQCYHe1IwUCH2wOLZGsBAQFukDkwAG0PnAS1B954VK2rAjZCLgf3HP
'@thumb+ vvXb95IbClNA3URAO1F6xS+rqheqgKWIDZblVg5yFw88u7afsnYEvoB6g55tO4/TMQ/wjo2A9qJ/6yiO9Mh+qhLtBwzdB2K1+5G9T0AjkC0SbcCW6U+jTt/GGfM7udR8+OH6qF+kDZMU4L1PAEWejXsgvsAP82cL
'@thumb+ sQaPnMdqASlHijCdByStSEOQLUN/Bt3gX2OVCK9pbDgDLIEZVr9gEt/+mQPxfUBuSByNARaHvn6NmkT0lh4OGhXZyPAgYGBgBH7jVjNRVUUQAAAABJRU5ErkJggg==
