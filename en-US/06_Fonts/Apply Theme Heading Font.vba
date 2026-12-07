'@id apply-theme-heading-font
'@name Apply Theme Heading Font
'@desc Apply theme heading font. [Click] Heading font (East Asian). [Ctrl+Click] Heading font (Latin).
'@author Xiaowan Briefing
'@icon heading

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

Public Sub bt_ThemeFontMJ()
    On Error GoTo hexit
    Dim ofontName As String
    If isCtrlPressed Then
        ofontName = "+mj-lt"
    Else
        ofontName = "+mj-ea"
    End If
    SetFontName ofontName
    Exit Sub
hexit:      WriteLog "bt_ThemeFontMJ", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAGAAAABgCAYAAADimHc4AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAANJSURBVHhe7dzLaxNRGMbh80
'@thumb+ 0SiCjtxlYXpsVVW+nChUhpixdw4b/hQnAjIiIo2oXowoWXgu51oeBCqHsLOtDbogsv0BqxSJKCBbOwXmrQdI5n0g+8NMlMxPLS8X2gnflOz2byyww00Ir5C7v2DB/1guCUFekVa6pGzIQxcr84PzGuWxKtu3doIB
'@thumb+ B7wV1zfziLtYtuvr44P/2otqEFLQfo6hu66A6X16bfWWuvlF5NjeiYSLm+wRPuTXfLiKR16Rd2tNiZOWt8v6oLkVJ6jKWrb/iIO9xZm9YTkQPtHbmF5XLphS4lSvjOdxc55r48XfqDDLR/CT6565/ShUix74Du7o
'@thumb+ PZYMv3t+5F3qlLdbm7YMn7mtldKPgVXUoMd/e/dIfaY6cRa2yluprJvXvtl3WpqQYl1wu2VvdFvfihcE+4V8fEyPUMhtfU9MUPiZFsyvsWPiliiR3AWzV1nnn1tbJ3s/CMbNPTSGIlq6eRYgegjcEAYAwAxgBgDA
'@thumb+ DGAGAMAMYAYAwAxgBgDADGAGAMAMYAYAwAxgBgDADGAGAMAMYAYAwAxgBgDADGAGAMAMYAYAwAxgBgDADGAGAMAMYAYAwAxgBgDADGAGDx/0y1Z+iQ9cwTHZuy1pz2rHmmYyIEYvaKmJs6NmUDe6yUn7qrY1MbEu
'@thumb+ B/10oAPoLAGACMAcAYAIwBwBgAjAHAGACMAcA26Ddhe9UGJq9DIohnetz3czo2Bf8oQgJzuJCffKpjIrT0WRg/itg8GACMAcAYAIwBwBgAjAHAGACMAcAYAIwBwBgAjAHAGACMAcAYAIwBwBgAjAHAGACMAcAYAI
'@thumb+ wBwBgAjAHAGACMAcAYAIwBwBgAjAHAGACMAcAYAIwBwBgAjAFiClKmqqf/VOwAK6n0rDW2omNDtT3ZdKL+W1ao1JGesdYu6diUTQUTehopdoD3c/5nMTKiY0PhnsJz/4OOyeH7VbH2pE4NuTfg7cW5mTc6RmrpEV
'@thumb+ TsTI9aa+7pWM+DcI+eJ04xP/3Q3QXXdFzH/Wy8IpnzOsaS0mM8hULwsVwaa9vetSxi+t1KW7gc3poicqk4P3km3BOuJZW7/sftHbkFd6/vd2Pt+t0rUHZvzBulHZnjK7N+5GP6J2N+AGtz5AgU1gwFAAAAAElFTk
'@thumb+ SuQmCC
