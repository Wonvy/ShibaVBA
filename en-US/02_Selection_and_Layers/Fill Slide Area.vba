'@id fill-slide-area
'@name Fill Slide Area
'@desc [Click] Resize selected shapes to fill the slide, or create a full-slide rectangle if nothing is selected. [Ctrl+Click] Stretch horizontally to the slide edges. [Alt+Click] Stretch vertically to the slide edges. [Shift+any of the above] Lock aspect ratio.
'@author Xiaowan Briefing
'@icon mso:DiagramExpandClassic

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

Sub bt_FullScreen()
    On Error GoTo hexit
    Dim oSld As Object
    ' Dim oSld As Slide
    Dim oSld2 As Object
    Dim oShp As shape
    Dim sWidth As Long
    Dim sHeight As Long
    
    Dim oCtrl As Boolean
    Dim oAlt As Boolean
    Dim oShift As Boolean
    If isCtrlPressed Then oCtrl = True
    If IsAltPressed Then oAlt = True
    If isShiftPressed Then oShift = True
    
    sWidth = ActivePresentation.PageSetup.slideWidth
    sHeight = ActivePresentation.PageSetup.slideHeight
    
    If ActiveWindow.Selection.Type = ppSelectionNone Then
        ' 创建填充矩形
        Set oSld = ActiveWindow.Selection.SlideRange(1)
        With oSld.Shapes.AddShape(msoShapeRectangle, 0, 0, sWidth, sHeight)
            .Fill.Visible = msoTrue
            .Fill.Solid
            '.Fill.ForeColor.RGB = RGB(255, 255, 255)
            .line.Visible = msoFalse
            .Select msoTrue
            Application.CommandBars.ExecuteMso "ShapeFillMoreGradientsDialog"
        End With
        Exit Sub
    End If
    
    Set oSld = ActiveWindow.View.slide
    'Set oSld = ActiveWindow.Selection.SlideRange(1)
    
    If ActiveWindow.Selection.Type = ppSelectionShapes Then
        For Each oShp In ActiveWindow.Selection.ShapeRange
            With oShp
                .LockAspectRatio = oShift
                If oCtrl Then
                    .left = 0
                    .width = sWidth
                Else
                    If oAlt Then
                        .top = 0
                        .height = sHeight
                    Else
                        .left = 0
                        .top = 0
                        .width = sWidth
                        .height = sHeight
                    End If
                End If
                
                Call .Tags.add("Sel", "Y")
            End With
        Next
        
        ' 取消选择
        ActiveWindow.Selection.Unselect
        
        For Each oShp In oSld.Shapes
            If Len(oShp.Tags("Sel")) = 0 Then
                oShp.Tags.Delete ("Sel")
            Else
                oShp.Select (msoFalse)
                oShp.Tags.Delete ("Sel")
            End If
        Next
        
    End If
    Exit Sub
hexit:     WriteLog "bt_FullScreen", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAVSSURBVFhH7ZdtTFNnFMf5YE
'@thumb+ y2fSBbSFz2bQazGEBgWeJiJ1qk8i4I6pLJB7NNES2iMlreClRAUXCARQRFEYbo4suAtpTy1gK1gLgYM6fIDPJSwSKgvBVp4Z6d5/Y2QLFawO3L9k9Obu/z3HvO7/yfp/e2NnP10dr1Hzv6hn3OnP7rWul+uPAia1
'@thumb+ 82jzmfqxVfeB9c4xgY8TWJ1c6edsz4+9Gnrq4fuEcUngrOUMM3odkCZpjWhr3ZnK3R10t9EiqeeAvKp7zjy6d8k6SN7MOX9+L0CuNVy5ST/5H1PgnimR2Zd4C1L4tPxljhF+040dezfZNkI0Hpt4HABWc0M0c1+A
'@thumb+ tl4BF1NcuRs/tDOsly5BwcuclPWEknZn2fceirENEnPgmSqu1pjRB0qgm8EirHN8eUS9z4FcJN0eWZnDhxZ2BaAwQerwf3I4URTJqlyzUocqNvogSC0lXgFXsrxUcgPk8KB6YpgRMvafnhTGO46HKZf2Fu2vqi/C
'@thumb+ zW0dwavt+xKg1xxi9Jcmd3aORaZ4c1GxwcHNycnJw2WgoXFxc3FsrR0XG+ayaAAOwIE3f6CmXjASeU4H+sqqGsuetHiqIaYI4Mhum2IxfUFT4pCghIlg/IVfeilIq6KaVSCQqFwmKoVCrIycnR29vbr2NKG2UC2J
'@thumb+ ZSA9uSqyHwhAJtF/+5K/aSq364K3xY21s9rNVIenue1oyMjDQhUG36zfu3/E82A5t3c1x4Ov8gjr1m+N4quVyut7W1tQyAXaMTdYDnf2wMFaV8GXL8+Nqdyan22xNTbT7zchkY6N+JeX4NP1HstyYgJnHV5v0Hwi
'@thumb+ KO7jIY9AZjiTmiKObDrKRS6SQCODGljXLZEeXmnyyn15wUD0itg+0nG2DHz60YdyAwXQ0+SbJbj3peHsVONRhTurFR9ZBWU/9qsK/uxQttO5Of1ox+AiZ6amH0UTHonqmAmtEzMxYA1vkdYm3lXXvtFVf2Gjehjh
'@thumb+ NbNsjm3dCy+TcG2PzftJ6CioLnQ+NkLzxl8rxFFIx3SWHwNt8Y6jiY7FMzcxYAVuGutGeHrKNj03fO7G0he7jRKeFhPyVxD/CS9/Vo+kjn3UyOt4qipuHV/RwszoOhFgF9HH1cysxaADDXubMi9cy0fpKaMUxQ04
'@thumb+ YJ5l4rhQ50io3dq6JgsBkd6H+HA2ZamZeXd5+5fkma0Y/BRHc1jDy8hHugCajpd+wBMxGAe8z1713/AywbYHJqGh50D8PwmFUPvgVaFgApniN5AJ4CKcT/0gaDI5PMjFH9wxNQfa8XegbGmJGFWjIAXVz8ALwSK8
'@thumb+ nrGd+SUkgoQYhRoxPalzoaaivCcc+poL33JT1uriUB6KYMdOekOD6S6fcFvjHBI14CwtK7oBkcBxHCsWPE4I3zW+IkEHa2CR5rXjEZZrVoANI5SU66NhU3hZ+wiu448UoblCg6YHdGHXjidWTOAx0iEO2a+U4sCk
'@thumb+ BHipt1bh7ECU9BJSRf+x1KlX9ByFwIdGI/QnQ8m3XCKoD8fCNAflU7JpNaLG4KAkEcIhBXlU8Qon6eEwdyZ5fDKoAL5/NpgIO4mbbgOpsXfFPMhbii7JjnBNkT3DwV6PAXQ211lfUAEefVwME1Ni9mKRY4cdrohM
'@thumb+ lB7RgF9bVy6wFCcf1YvHJ6La0N91gJ4K9niC1qhQL5I/j2ZA197o0gzxcLcFb6EKIKWyEOv9+LiZjiNuDhfWUt3fhgegYxRW0gKLkLY/hSrLMGIDc3t4MA/BOSyWRgZ2fnzNR6o1ZwudwCkUjUmJWVqTiDQY6LDf
'@thumb+ q+zExFJoZpDHM28Pn8avz/sJqp9Z+Xjc3f7ZIxQlQIdX4AAAAASUVORK5CYII=
