'@id apply-theme-body-font
'@name Apply Theme Body Font
'@desc Apply theme body font. [Click] Body font (East Asian). [Ctrl+Click] Body font (Latin).
'@author Xiaowan Briefing
'@icon pilcrow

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

Private g_UsedFontName1(3)  As String

Public Sub bt_ThemeFontMn()
    On Error GoTo hexit
    Dim ofontName As String
    If isCtrlPressed Then
        ofontName = "+mn-lt"
    Else
        ofontName = "+mn-ea"
    End If
    SetFontName ofontName
    Exit Sub
hexit:      WriteLog "bt_ThemeFontMn", Err.Number, Err.Description
End Sub

Public Sub SetFontName(ByVal ofontName As String)
    On Error GoTo hexit
    Dim oShp As shape, bShp As shape
    Dim oShpFirst As shape
    Dim i As shape
    
    If InStr(ofontName, "+m") = 0 Then
         g_UsedFontName1(1) = ofontName
         g_UsedFontName1(2) = ""
    End If
    
    If ActiveWindow.Selection.Type = ppSelectionNone Then Exit Sub

    'Select Text
    If ActiveWindow.Selection.Type = ppSelectionText Then
        With ActiveWindow.Selection.TextRange.Lines.words
            .Font.name = ofontName
            .Font.NameFarEast = ofontName
        End With
        Exit Sub
    End If
    
    'ChildShape
    With ActiveWindow.Selection
        If .HasChildShapeRange Then
            For Each oShp In .ChildShapeRange
                Change_FontName_new oShp, ofontName
            Next
            Exit Sub
        End If
    End With
  
    
    'Shape and ShapeGroup
    For Each oShp In ActiveWindow.Selection.ShapeRange
        With oShp
            If .Type = msoGroup Then
                For Each bShp In oShp.GroupItems
                    Change_FontName_new bShp, ofontName
                Next
            Else
                Change_FontName_new oShp, ofontName
            End If
        End With
    Next

    Exit Sub
hexit:     WriteLog "SetFontName", Err.Number, Err.Description
End Sub

Function Change_FontName_new(oShp As shape, ofontName As String)
    Dim i As Integer, j As Integer
    With oShp
        'table
        If .Type = msoTable Then
            With .Table
                For i = 1 To .Rows.count Step 1
                    For j = 1 To .Columns.count Step 1
                        If .cell(i, j).Selected Then  '= True bug
                            With .cell(i, j).shape.TextFrame.TextRange.Font
                                .name = ofontName
                                .NameAscii = ofontName
                                .NameFarEast = ofontName
                                .NameOther = ofontName
                            End With
                        End If
                    Next j
                Next i
            End With
            Exit Function
        End If
        
        'other shape
        If .TextFrame.HasText Then
            With .TextFrame.TextRange.Font
                 If g_UsedFontName1(2) <> "" Then
                    If val(g_UsedFontName1(2)) > 0 And isCtrlPressed Then
                        .size = g_UsedFontName1(2)
                    Else
                        g_UsedFontName1(2) = .size
                    End If
                 Else
                    Debug.Print ".Size", .size
                    g_UsedFontName1(2) = .size
                 End If
           
                .name = ofontName
                .NameAscii = ofontName
                .NameFarEast = ofontName
                .NameOther = ofontName
            End With
        End If
        
    End With
    
    Exit Function
hexit:     WriteLog "Change_FontName_new", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAGAAAABgCAYAAADimHc4AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAbBSURBVHhe7Z1fiFRlFMC/c3
'@thumb+ dGVhHZB1OjdTYjcmYTVEpyXWESEuwhMCgocjHBoB4EhaCHEpV886ECw0JDQaNIBR98KPChJXfUCjSQ3ZlloWZmQ2uFMiTHndl7Ot/M0Vz3zr3fvXd2745zfg97z7m7O6739/298313QM0gXV3pdru9vAIA1iLgcl
'@thumb+ B0VGohf9sIUDifvvr6nShAhSX6crBkxfeNDfbf4tNTmHYBXSvTHfZ4+TVA9QalaxVArPad1oAK2G/WhP1ifvhClk9NYtoEJFLrX0DErQrwFSrp7Xy6JSEJ2RLE1jjVhIYL6Ez2rLAUHKKSvp5PCQTauK2Yyxzj9B
'@thumb+ 4WH0Ojm5pEat1HdPEvy8V3wIJejibREAGdqZ7N9p3yEFWona3WxptCTY3jdQktIJHqfddCOEkjmyV8SnCARkWOI6HgAtLpWCLZe4iiA1LqvbFsOM3hJAJ1wo90p+fPtcsn6cJv4lOCC4jqRDE70MfpJPzXACr57V
'@thumb+ j+Si6+GTQEPVWyYu9wOgXfNWBpqvcw/dJ2TkOjJyp0KNEM93rtjF/geQ5coTnJ3wDqCqeuUIlNmvZp1LZfpOtR4pSB6/T/yikbz9LQ82c+6YgvAdThfkCHD2tZMPSkhP7RL220z4wunpNV/f0V/lYg6G+ilzQBvy
'@thumb+ 8MZTZw4gq95lE6vFnL3AG7siyfu6QLUSCMm6Cu7nWrqGjs4dQ3VALPKYSXikMDqcLQwP7R7IWrYS/+w4CRAH0TDRGOBxrtoBoBVD3FbGZjIXv+LJ8VGCMBOK+sS/6KWuaLY7et2Op8duAi58IDeAro6k4voUZ2J6
'@thumb+ dmIFLTgn3U1GxzuxUrGAhALL/n/24m7KIO7wQngguuArj0v82pEfTz+wrZgYOcCh64CqCWZIuf0k8X/xSNcvZyKhjgIaD6LpYReqJjQWwHp4IhdQXocT/NHFdx6gnVlN35wf6As9nWpa4AG2EzhyZcLSyOfcax4I
'@thumb+ O6AkBhmkNPqO0/LbPaYDgKqM589QoGQyzAMxwKPnGuAXMrq4xHP6hG8oMZo7uMwlQcBSDgkxx6Ayj3d0LgLAChk0NP0Fa/cCgEwFEAAC7m0BPqrOVeTwic+wAFHRx4Asq6waEQgDoChJlCBESMswB88E3m+qCyZ/
'@thumb+ 1S8dmMowCahOU49AQBVnIoBMBZgAWOa9kd8XHDTpiKo4C2ibK5AFTPciQEwFFAbZ0LGg0v9QKmzu615jNnYRLOnXAVOMeBJxa2vc+h4JO6AtDG7zj0BnGL1IJg1BVgtcW/5dAbgJjUgmDUFaDfXtQLTzn1RteCZE
'@thumb+ +QxVstjUsfoEeY6lMOvaFaAGCd1HsH+IxggKuAwqL41zQpM175S8KS1Y0b6bTsmDHEVUD1fV5Un3BmBsCmxJ/lA5wJHrgLIKzb1dUOo7XMFNi5NNl7XJojbzwF5PP9JWXbuzg1BkBtabcrP3Qtf+5xPiU44ClAU8
'@thumb+ hdOEVNke+VD3phF1ptPy1N9e7VG7n5tHAfRgI0E5XyDr38kFMfwELqnPfYd8q/ahGPPpWW29f3YSzg95EfRwHxLRrvB1qABQAdWkS8rTJG/cNl/VgDvcO+2kS18KiJrok/Esl12+lqHua0iWjyTXp3KWQzR+iwu5
'@thumb+ YJYfEtQKN3OVJ/sJ9TIQSBBGiK2QzVAuyjPkHWBYUgsACN3geGqDZQbZB9AQEJJUCjt+JbVny17uT4lOCD0AI0+tZ1dYRh26/6uXknNEjAXfSM2fo3lqJwt/QNZjRUgEbfO9KjpLIdX0b9g76H5Pq0kFan4QLucm
'@thumb+ 24/0YxO/AxyVgDE3ZKD1tJyJXqA02Fe/ieCYcmnY51/jGetFAllQXP0J/w/3N5UHUoQJ837cyeFzRbZ8IzL6DBtMzzgoTpQQREjAiIGBEQMSIgYkRAxIiAiBEBESMCIkYERIwIiBgREDEiIGJEQMSIgIgRAREjAi
'@thumb+ JGBESMCIgYERAxIiBiREDEiICIEQEhGcf2UGtgRUBI9BJMDgPR9AKCbZ2dPTR/DQCYBgEzt+NHmiAHUMEdDqedlhGAqGblJ3y0jAAA8PnEl5nhYRDQ1Bs+ml6A6QdBozJvgsDwZxuxPbfpBVDbbrQHDRAvcegJGH
'@thumb+ 4sC4ka4TAwzS/Asj832Hc2Wrbjxs870h9KRKXb88G1JP8LDgPT9AJGBy+OUJHdWG9Cpvcto40v+52xWla8jw7OtQuxQq+5rZjLHOMzgWnjY1Pzz1ixsGDRY6fpss2jPiFBV30OAgxTfKQE8devZc/73sN1cyx/6+
'@thumb+ bTTxxdcMv+i9Il9Fr6+XfjNEf4xkLYVchlGvDZaUr9B942WNvSgyOTAAAAAElFTkSuQmCC
