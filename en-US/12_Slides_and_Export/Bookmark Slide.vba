'@id bookmark-slide
'@name Bookmark Slide
'@desc Saves unused or client-rejected slides to a separate PPT file. [Click] Save the selected slides to 'Bookmarked Slides.pptx'. [Ctrl+Click] Open the current bookmarked presentation.
'@author Xiaowan Briefing
'@icon mso:AddToFavorites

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

Sub bt_FavoriteSlide()
    On Error GoTo hexit
    

    ' 检查是否按下Ctrl键
    If isCtrlPressed Then
        Dim app As Object
        Set app = Application
        If app.Presentations.Count = 0 Then Exit Sub
        Dim activePres As Object
        Set activePres = app.ActivePresentation
        If activePres.Path = "" Then
            MsgBox "Please save the current presentation first!", vbExclamation
            Exit Sub
        End If
        Dim currentPath As String
        currentPath = activePres.FullName
        Dim currentDir As String
        currentDir = left(currentPath, InStrRev(currentPath, "\") - 1)
        Dim filePath As String
        filePath = currentDir & "\Bookmarked Slides.pptx"

        If Dir(filePath) <> "" Then
            ' 直接用PowerPoint后台打开并显示
            app.Presentations.Open filePath, msoFalse, msoFalse, msoTrue ' WithWindow: True
        Else
            MsgBox "Bookmarked Slides.pptx does not exist!"
        End If
        Exit Sub
    End If
    
    

    ' 下面是您的原收藏逻辑
    Dim app2 As Object
    Set app2 = Application
    Dim activePres2 As Object
    If app2.Presentations.Count = 0 Then Exit Sub
    Set activePres2 = app2.ActivePresentation
    If activePres2.Path = "" Then
        MsgBox "Please save the current presentation first!", vbExclamation
        Exit Sub
    End If
    Dim selectedSlides As Object
    
    If ActiveWindow.Selection.Type = ppSelectionNone Then Exit Sub

    Set selectedSlides = app2.ActiveWindow.Selection.SlideRange

    Dim currentPath2 As String
    currentPath2 = activePres2.FullName
    Dim currentDir2 As String
    currentDir2 = left(currentPath2, InStrRev(currentPath2, "\") - 1)
    Dim filePath2 As String
    filePath2 = currentDir2 & "\Bookmarked Slides.pptx"

    Dim favoritePres As Object
    Dim isNew As Boolean
    isNew = False

    If Dir(filePath2) = "" Then
        activePres2.SaveCopyAs filePath2
        Set favoritePres = app2.Presentations.Open(filePath2, msoFalse, msoFalse, msoFalse)
        isNew = True
    Else
        Set favoritePres = app2.Presentations.Open(filePath2, msoFalse, msoFalse, msoFalse)
    End If

    If isNew Then
        ' 删除现有幻灯片
        Dim i As Long
        For i = favoritePres.Slides.count To 1 Step -1
            favoritePres.Slides(i).Delete
        Next i
    End If

    ' 将选中的幻灯片复制到“收藏页面.pptx”
    Dim slide As Object
    For Each slide In selectedSlides
        slide.Copy
        favoritePres.Slides.Paste favoritePres.Slides.count + 1
    Next slide

    ' 保存并关闭
    favoritePres.SaveAs filePath2
    favoritePres.Close
    Exit Sub
hexit:     WriteLog "bt_FavoriteSlide", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAUVSURBVFhH7VZZUJNXFM5Txz
'@thumb+ 60fe5Mn/Sl24wzjpZpp6PddCqUlqk4mUq1slVLIAkgW/KHhFKsQIFWEJRdETGRHZphtEDZl7JNQJCCOEVpgYQEkIQkkJyee/OzhIZFqTz5zXzD8J977/nOdm84a8Fl+HxRcbYmrCBNw5TlajykwRLWtDPgSvgRkR
'@thumb+ XXQFSYCTLldfhKFhzHmnYGXEYQKi7OhrCbl0FSlgsnZMHnWdPO4MuQ7/jLAsqvAlccIGVNG+L0kTdfSxS+6xwfsP+zn3gHXNYySeDkGhtw8IMTnx54id1iA5cR8rlifgSJ3D3MP8grPlJJ0k8EiIuywCcxquZYKC
'@thumb+ +Y2LkSYZh7OE/k5Ob8Orudwtdtz+67ZRGl0/2FMDtSDdPDd9bwN5gbuQ3jrcmGkoSvvdhtNoTkp5giy68BiVpcnEVrH1qQtsyIwgz6ndglpbkgLsmBo/6nTrLbOX6ub+zpLw0pMf5VDQAW5AaYvwcVKd/Y9xQ6mV
'@thumb+ qKeImrBYSu+h6hSIcw+RVw4XtxyV5ft7d2DyqlJaaxRtbDJrCMQ0XyKfueCr2RuiBT5tOGIyTRLju/kQoiLMOSTYrTwWBfHPL28EgSHH5noDTo18eqbDBr+sCkHQbj1OC6NOmGwapuQQGn7QV4yM4xHtGhPx4NCZ
'@thumb+ C6hAvCfZJktSTtRICoKBPOXIxu/lwkEH0k9Is8EuQf+aHQn+FwXt7bep3XalUlgLohGibromCiTroh1Uhj5wWouOTjeKqKYo5JK5nDHp/4efPEJStT4BzEE+XxnFzbsn0z6tM8Uxsue6bUZpzNG6kSTc+0xMBkfR
'@thumb+ QVsBnVSGNX7LoCdvWWhPxz9xZf+f4Zb6EIy0AFYNo/FvoxjeleOXA/GUzdcch4MHXFga41FjStv6CA77dENdKI+9YV0FMUPKSSBxQe9PMNYkpzaMORmpO011/xTCXOlw6b+D0SNO0XQf+wCTRtP2OEMjtnjrglAb
'@thumb+ 1yf8V7vt7CcGy8kAK8B3DsDvH9mLp0zxR7AVLQ9V6HReMMzPQXwUQtY+fMEbckoKNAcJvDeeXtfe5feO8/7ua577ibD2fXq3urM77NI6mnh7HRzo3aRk//qA2bjHzDWrPOHHFTAV2KwJ7xuihDtzywSSXn1/QqBL
'@thumb+ UqBb+mW+7fOFR5TjtVL8FIxTBRHQ6TjefBNDNKBZhnHmEvJMJ4dZjNznISu/6JBPwhD+yw4FiRRcvsjIWFgUww/FkMur6bMN1XgKnPh8f374DFbKACrIsmmHtQCzpVHrVP47qZ/lsw1ZH6ZAI65MJOsmBlE5ntKN
'@thumb+ B2ZeJFMkSdbRUm3QPQ9eTSM5ZK8xQCbKQdjynWP2wGq8XMunAMq3URDH932iYDG3X1OU8tgBJFTDb8ALODZbA4r2Xd2cNimsPSVNH+oOvXnLE9AYQYEckGyYQjmLBMkw0xuEbicP/2BZD7vDkejOoB1qU9FvQaej
'@thumb+ mtTf0Sty2AXDba7izsfr3NoUED+tEmME/bxtFqWYTZe6U0S47uhG0KwInAg2eHlNQZmQptdzZ9ZDTtyaAfa8dxNMP8RC/99v8LwJtO3RSLETdQqlsSbJHid/qXNmg5GMY61n0btikAn9OmC3i5pOH/5P1fU2fiEK
'@thumb+ lpSUIm0PV2duT2m5CklTr+7+Er9vXfhM0EvNipCByE4WQw46PzLLiAJOdXXvJNZH3a4QV5wsmk1gKBsv4qr+xZsBHZks+vSmPcl39RP8dzcDgczr/UCg1XB8sq0AAAAABJRU5ErkJggg==
