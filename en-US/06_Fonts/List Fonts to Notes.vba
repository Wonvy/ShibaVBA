'@id export-font-notes
'@name List Fonts to Notes
'@desc List all fonts used on the selected slides as reference labels below each slide.
'@author Xiaowan Briefing
'@icon mso:AsianLayoutCharactersEnclose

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

Sub bt_FontsNote()
    On Error GoTo hexit
    Dim oSld As slide
    Dim oShp As shape, bShp As shape
    Dim i, oCount, a As Integer
    Dim sFonts As String
    Dim arrFont() As String
    Dim sWidth, sHeight As Double
    Dim oTop, oheight As Double
    Dim oShift As Boolean
    Dim oCtrl As Boolean
    Dim oAlt As Boolean
    If isShiftPressed Then oShift = True
    If isCtrlPressed Then oCtrl = True
    If IsAltPressed Then oAlt = True
    
    oheight = 46
    sWidth = ActivePresentation.PageSetup.slideWidth
    sHeight = ActivePresentation.PageSetup.slideHeight
    
    For Each oSld In ActiveWindow.Selection.SlideRange
        With oSld
            sFonts = ""
            oTop = 0
            For i = .Shapes.count To 1 Step -1
                With .Shapes(i)
                    If .Type = msoGroup Then
                        For Each bShp In .GroupItems
                            sFonts = getShapeName(bShp, sFonts)
                        Next
                    Else
                        sFonts = getShapeName(oSld.Shapes(i), sFonts)
                    End If
                End With
            Next i
            '添加字体文本框
            arrFont = Split(sFonts, "|")
            For a = LBound(arrFont) To UBound(arrFont) Step 1 '字体数组0开始
                If Len(arrFont(a)) > 0 Then
                    With .Shapes.AddShape(msoShapeRectangle, sWidth - 300, sHeight + 1 + oheight * a, 300, 46)
                        .line.Visible = msoTrue
                        .line.Weight = 1
                        .line.foreColor.RGB = RGB(242, 242, 242)
                        .Fill.Visible = msoTrue
                        .Fill.Solid
                        
                        .Fill.foreColor.RGB = RGB(255, 255, 255)
                        .TextFrame.TextRange.Text = "Font: " & arrFont(a)
                        .TextFrame.TextRange.Font.size = 20
                        If oShift Then
                            .TextFrame.TextRange.Font.NameFarEast = "Microsoft YaHei"
                            .TextFrame.TextRange.Font.name = "Microsoft YaHei"
                            .TextFrame.TextRange.Font.NameOther = "Microsoft YaHei"
                            .TextFrame.TextRange.Font.NameAscii = "Microsoft YaHei"
                            .TextFrame.TextRange.Font.Bold = msoTrue
                        Else
                            .TextFrame.TextRange.Font.NameFarEast = arrFont(a)
                            .TextFrame.TextRange.Font.name = arrFont(a)
                            .TextFrame.TextRange.Font.NameOther = arrFont(a)
                            .TextFrame.TextRange.Font.NameAscii = arrFont(a)
                        End If
                        .TextFrame.TextRange.Font.Color.RGB = RGB(0, 0, 0)
                        .TextFrame.WordWrap = msoFalse
                        .TextFrame.TextRange.ParagraphFormat.Alignment = ppAlignLeft
                        .TextFrame.MarginBottom = 3.6
                        .TextFrame.MarginTop = 3.6
                        .TextFrame.MarginRight = 7.2
                        .TextFrame.MarginLeft = 20
                    End With
                End If
            Next
        End With
    Next
    Exit Sub
hexit:     WriteLog "bt_FontsNote", Err.Number, Err.Description
End Sub

Function getShapeName(ByVal oShp As shape, ByVal sFonts As String) As String
    On Error GoTo hexit
    With oShp
        If .HasTextFrame Then
            If .TextFrame.HasText Then
                'Debug.Print "Text: " & .TextFrame.TextRange.Text
                With .TextFrame.TextRange.Font
                    'Debug.Print "Name: " & .Name
                    'Debug.Print "NameAscii: " & .NameAscii
                    'Debug.Print "NameComplexScript: " & .NameComplexScript
                    'Debug.Print "NameFarEast: " & .NameFarEast
                    'Debug.Print "NameOther: " & .NameOther
                    'Debug.Print " ------------------ "
                    If .NameFarEast = "" Or .NameAscii = "" Or .name = "" Or .NameOther = "" Or .NameComplexScript = "" Then
                        sFonts = getFontName(oShp.TextFrame.TextRange, sFonts)
                    Else
                        If InStr(sFonts, .name & "|") = 0 Then sFonts = sFonts & .name & "|"
                        If InStr(sFonts, .NameAscii & "|") = 0 Then sFonts = sFonts & .NameAscii & "|"
                        If InStr(sFonts, .NameFarEast & "|") = 0 Then sFonts = sFonts & .NameFarEast & "|"
                        If InStr(sFonts, .NameOther & "|") = 0 Then sFonts = sFonts & .NameOther & "|"
                    End If
                End With
            End If
        End If
    End With
    getShapeName = sFonts
    Exit Function
hexit:     WriteLog "getShapeName", Err.Number, Err.Description
End Function

Function getFontName(oTrg As TextRange, strFonts As String) As String
    On Error GoTo hexit
    Dim tt As TextRange
    For Each tt In oTrg.Characters
        'Debug.Print tt.Text
        With tt.Font
            If InStr(strFonts, .name & "|") = 0 Then strFonts = strFonts & .name & "|"
            If InStr(strFonts, .NameAscii & "|") = 0 Then strFonts = strFonts & .NameAscii & "|"
            If InStr(strFonts, .NameFarEast & "|") = 0 Then strFonts = strFonts & .NameFarEast & "|"
            If InStr(strFonts, .NameOther & "|") = 0 Then strFonts = strFonts & .NameOther & "|"
            'Debug.Print " Name: " & .Name
            'Debug.Print " NameAscii: " & .NameAscii
            'Debug.Print " NameComplexScript: " & .NameComplexScript
            'Debug.Print " NameFarEast: " & .NameFarEast
            'Debug.Print " NameOther: " & .NameOther
        End With
    Next
    getFontName = strFonts
    Exit Function
hexit:     WriteLog "getFontName", Err.Number, Err.Description
End Function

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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAS8SURBVFhH1ZdZSJxXFIBN6U
'@thumb+ taLCl98cGQ4IONgg8ihIItIoiCuCJkrAuuuCtqqYqO4r7vWnFBqdK61A2l+hBwrFoLmtgKCSJ135cm7tpxRE/PuXMnM86M4z+2fcgHF/7/zv3POffcs9wxeF95YGFh8djS0vKJlZXV5+bm5g9x7iP5T/8TDg4Oj0
'@thumb+ JCQqLEYnFnSUnJ66qqqrf19fWyuro6aWVl5U5hYeGLhISEJn9//6/NzMw+5Z/9e+zt7Y1jY2OLUcn2yMgIrK+vg1QqBXVOTk5gcXERBgYGAI2ZCQ0NjTUyMrrPxdwNPz8/EQpbnJqagvPzc67qdg4PD2FoaAhSU1
'@thumb+ N/8/T0fMrF6UdERIS4ubkZ9vf3uVj9WV1dhYqKijcBAQFuXKwwoqKixD09PXBxccFF3Z2DgwOoqak5CQoKcuLidePr6/uMdi5EuUQiga6urlvXkheLiop2XFxczLga7bi6uhrn5uau0xkKoaysDDAr+Jtu5ufnAb
'@thumb+ PkOar5UK5NCzExMaUUcAqOj49hbW0NVlZWNAadb15eHqSkpGj9nQat2dvb49IA6FgxTZ9xdddxcnJ6WF5e/pdMJuPLgaWUj48PREZGAsbFtREdHc3mtf1GAzcDeJwUhFwawO7uLqSlpf2C6j6Qa1UBgyRydHSUL5
'@thumb+ XT3d0NmA2wvLzM8n9jY+Pa2NzchK2tLY158hr9lp+fDzk5OVyaHIwvqaOjo2Zq4ll208eqkAHx8fH8TX8w+iE7O5u/yZmcnCTvfMvVyjE0NPykuLj4lXqFa29vh/DwcPY8OzsLmZmZbEfaRkFBAQtKeh4eHmbflJ
'@thumb+ aWUjFizwpokxiMP3DVckxNTR9VV1e/4WveQa6fmJhgzxRQra2t0NbWxgxTHX19fdDQ0ADu7u4QHBwMikCemZmB6elp9qzg6OiIMudXrloOdTVqLHyN3pChGFwsKygmdHF2dgZZWVmvUK0yEKml1tbWanaYWyB3kk
'@thumb+ fi4uKgo6MDVDPoJk5PTyE9PX0a1d6Ta0dMTEyMsdvpNl0L6DXw9va+ddeqUGnG2jHEVb/jPna9l2Sdgp2dHejs7GSDyq366O3thaSkJMC2C/39/SxjtK0jD1EsKKDjwiCs53qV4OT3S0tLfBkAPVMe06AIVx+YNa
'@thumb+ wYYf1g77gBjTU0KHPGx8e5VACqNXixCeVqlWDFEw0ODvJlwqA8JyOEcnV1BXiDOrC1tTXlapVYW1s/wEY0RzcboehrAHk1MTHxJ65SE3RNHN1khKIw4PLyks/cDO2+sbFRJhKJvuTqNLGxsfk4OTn5BdVybagrwu
'@thumb+ IFYWFhggyggobG1nJVN+Ph4fEUS+q+tjsBZQmlXkZGBis6gYGBrNzS7nRBrsdC9TvWm8+4Gt3QHQ7de6raywlSRFHc0tLCCs/Y2Bi7M+iCbsrYH/5E1z/h4oWBu3PG+//W3NwcF6UfZCy5HdNwws3NTT/lCpydnc
'@thumb+ 0xJn6mm8z29jYXrRuKh4WFBWhqajrHtvudYLfr4B56Q4TnLkHX/027ossJdTVqLBQXdOmkc6Y/Lhgjb9Hodi8vr6/49/8d6MovMJK/wVz+EVvqOHa112jYH6hQgnMNWJZD7Ozs7ubuO0ItVdnV3j8MDP4BGKugQl
'@thumb+ CERnEAAAAASUVORK5CYII=
