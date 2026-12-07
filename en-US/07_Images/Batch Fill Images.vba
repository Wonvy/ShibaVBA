'@id batch-fill-images
'@name Batch Fill Images
'@desc Select a group or multiple shapes to batch-fill images, ideal for mockup image replacement. [Click] Fill images in selection order, cycling automatically if there are fewer images than shapes. [Shift+Click] Adaptive fill while preserving aspect ratio.
'@author Xiaowan Briefing
'@icon mso:ApplyImageBackgroundTile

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

Sub bt_PictureBatchFill()
    On Error GoTo hexit
    Dim pic As String
    Dim oDirPath As String
    Dim oCount As Long, i As Long
    Dim arrPath As Variant
    Dim arrPathCount As Long
    Dim tempPaths As String
    Dim oShp As shape
    
    Dim fd As fileDialog, it
    Dim oMod As Integer
    
    Dim oShift As Boolean, oCtrl As Boolean, oAlt As Boolean
    If isShiftPressed Then oShift = True
    If isCtrlPressed Then oCtrl = True
    If IsAltPressed Then oAlt = True
    
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then Exit Sub
    
    oCount = ActiveWindow.Selection.ShapeRange.count
    
    Set fd = Application.fileDialog(msoFileDialogFilePicker)
    With fd
        .Filters.add "Images", "*.gif; *.jpg; *.jpeg;*.png", 1
        .AllowMultiSelect = True
        If .Show <> -1 Then Exit Sub
        For Each it In .SelectedItems
            tempPaths = tempPaths & "|" & it
        Next
        arrPath = Split(tempPaths, "|")
        'tempPaths = Right(tempPaths, Len(tempPaths) - 1)
    End With
    
    '图片填充
    arrPathCount = UBound(arrPath)
    
    If oCount = 1 Then
        Set oShp = ActiveWindow.Selection.ShapeRange(1)
        If oShp.Type = msoGroup Then
            For i = 1 To oShp.GroupItems.count
                oMod = i Mod arrPathCount
                If oMod = 0 Then oMod = arrPathCount
                oShp.GroupItems(i).Fill.UserPicture arrPath(oMod)
            Next
        Else
            oShp.Fill.UserPicture arrPath(1)
        End If
    Else
        For i = 1 To ActiveWindow.Selection.ShapeRange.count
            With ActiveWindow.Selection.ShapeRange(i)
                oMod = i Mod arrPathCount
                If oMod = 0 Then oMod = arrPathCount
                .Fill.UserPicture arrPath(oMod)  '图片不足自动循环
            End With
        Next
    End If
    
    If oShift Then
        SelectShapeFillCrop False
    Else
        SelectShapeFillCrop True
    End If
    
    Exit Sub
hexit:     WriteLog "bt_PictureBatchFill", Err.Number, Err.Description
End Sub

Sub SelectShapeFillCrop(ac As Boolean) ' True 填充 False 适合
    On Error Resume Next
    Dim oShp As shape
    Dim oSld As slide
    If ActiveWindow.Selection.Type = ppSelectionNone Then Exit Sub
    
    Set oSld = ActiveWindow.Selection.SlideRange(1)
    
    For Each oShp In ActiveWindow.Selection.ShapeRange
        oShp.Tags.add "Fill", "Y"
    Next
    
    ActiveWindow.Selection.Unselect
    
    For Each oShp In oSld.Shapes
        With oShp
            If .Tags("Fill") = "Y" Then
                .Select
                If ac = True Then
                    Application.CommandBars.ExecuteMso "PictureFillCrop"
                Else
                    Application.CommandBars.ExecuteMso "PictureFitCrop"
                End If
            End If
        End With
    Next
    
    For Each oShp In oSld.Shapes
        With oShp
            If .Tags("Fill") = "Y" Then
                .Select msoFalse
                .Tags.Delete ("Fill")
            End If
        End With
    Next
    Exit Sub
hexit: WriteLog "SelectShapeFillCrop", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAXXSURBVFhHxZfrUxNXGMZD/y
'@thumb+ WntbWO01psp/XSzrTT1g+dXpwptjotom2KRVApTEAaY4QKo9U6XkAEc4GEpBhyIyGgiBJAvEBQFEhICBDAkBCevudkU0ImwYR+6DPzzu6enPe8vz1nd58TkaAsileEY7rB+sf0X3JFWdXV1cr29vZ+o9HoXDNMJj
'@thumb+ qanCY6Wq3W/ry8vD1lZWX5aeVSXjTf6LTZbP0ymaxKqC/Kslgsj7EOSSSSgvr6+hrhMiNpNJpWob4oi1EJ7SkVCc9jfqQFC6NGYHmJt5WUlIjr6urk/GItUf+F51bMuZoRCQV4k1qtbhLqpwfwYrwDHtP3mLTkIj
'@thumb+ z9kLelCxCaGcakNQ8e4166gTbeljEAG2TqVin8PVJEgl7eli7AUnAK0/fkmOoqRsj/gLdlDMAUWZymKZwTrjJYAhJbwkjQL1ytEyBRmQAkak0Ax6AbUmUvJmde8Ovp+UX0unz8PF7JAIYnZnGi8R7uj0bvNhSO4N
'@thumb+ 6wF4uh6IMbU0qAzgdufPSbHhsPKnDofAfGfPM4VtuNzT+rccX0SOgVVSLAiDuAr2UmvJanwBe/t2FofAaX2h7ijYNKlDXcRXgpIvRMAdAlFH/3iAY7j+uw9ddm5J3rwCl1L94v0uKt/CZcjYNgAFcFgBFPtPjWw8
'@thumb+ 3YVaxDdoEG35wy4Yy2H59KWrHpJxWfmRiEKh7AYbc4B8cXePFtVHwXFWcALLIJIv9iJx/og6MtHOKadZgPIpGUiNWK63JPIEzFzBw4lhfLzamy4nzrID4vu4lNh5Q4cYMglgGtRrMC0O2wOatbR2iaVasGYLHjmA
'@thumb+ 7vcIguDsFm4m26y77RAP6slIpNLUq5vteLN2mJEnNZsJnYK0B8RhBsedoG/LAa9SsAd7rszjM3n9C6KylBmyQ0vEDu2Q56OJ3Ykt8My30fLtbIxSa9Wq7r9WHjIVWSPIojWp775UkzqjQDtLxa1Dkm0GH6ewWg7W
'@thumb+ br0wl6vdsHvXA8mkoZlvteTMyE0PcsgLkwUCEpPdpQX3uOVoByfUlzYmEemMQTbxCP3Qvw0cvVpFaYhPoiUW5u7p6qU+WHL9bIxBf+WDsqZeViNvXSCknB7t27X8/JycmW0fnLctnvlbIKcY1cKpZLywu+27//E6
'@thumb+ G8SMQsVaFQnGavVLrR0NBQuW/fvuyCgoKPlUplZbI+qYL1Ly4u/lYoL8oyGAxP+WOdoeg1LKqtrT0nXGYklUplFOqn+SlejiA42YPQVL/QkNmnOOQfRNDTTePQA0PK2AuCnjvcir02MZZmXbwtXYBwYBQ++2FMmn
'@thumb+ 8gW7fzNqqfGcCir48X9zmKsDT3jLelC7A0P05WfBze9p+is0BalxuGpof43cSUyRKE555TPu38lukzSFoXQKIyAUjUmgAu9yyUDhcWw1ELjRC1bzbIz+OVDMA/t4hGu+tfK2fyJslNCTBCxb86acRG+mZXKHoxFw
'@thumb+ yjsrkPHxbrYXaOCb2iSgSYXQhB/FcnXj1wAwfO2jlMc9cTbD/WgsvG1VaeFCDm58x8YiYkIR8vvdaDLWI1H8jctwLBAGJ2HCvO3HIHmRCzZfEFB6oIntk7t3LzCsQqALvN7HTPMkuN+nnMyVjBbWREbDNR3niXD7
'@thumb+ KdLLl9wM0HYQCKxuvy+dAyd0v2e7wTMntmUPFWXmuO/gXRNMW9hsyOz5ueYjNtGuIHYMEg3iskCAKIQeyk5RjyLKBGXiFuIztuG5hKasdsJrILVu8n2EzecgVgMejiAMiOT+uGseHHG7xAYmz5RU07GiWOXL6Fwi
'@thumb+ u3sSFXARO52yXBjjU9Ht6WLJcF297tr7bxG2Dnl21jsMfbcYfNMuKaAeod41B1e5KG4rYbjV0TGPFHYKANxSztrMjdCpuUjWf99LJc70ydq6S4RmM/cIfQMRTA2AJwU69tE+qLRFKptMpo0GkYVTvtVFIF28VQIj
'@thumb+ /X6zQtzFKLiopyWvXalpflsmC5FoO+ydCqbSktLS0Uyv+fEon+AbaPjSxGoRRsAAAAAElFTkSuQmCC
