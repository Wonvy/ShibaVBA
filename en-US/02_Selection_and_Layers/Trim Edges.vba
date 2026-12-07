'@id trim-edges
'@name Trim Edges
'@desc Select multiple shapes or slides. [Click] Trim shapes extending beyond the slide edges. [Ctrl+Click] Force trim (use with caution): trim any shape type. [Shift+Click] Create edge-masking cover shapes on the selected slides.
'@author Xiaowan Briefing
'@icon mso:BlackAndWhiteBlackWithWhiteFill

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

Public Sub bt_ShapeTrim()
    On Error GoTo hexit
    Dim oSld As Object
    Dim oShp As shape, oShp2 As shape, oShp3 As shape
    Dim oSldR As SlideRange, oShpR As ShapeRange
    Dim oShift As Boolean, oCtrl As Boolean, oAlt As Boolean
    If isShiftPressed Then oShift = True
    If isCtrlPressed Then oCtrl = True
    If IsAltPressed Then oAlt = True
    
    If ActiveWindow.Selection.Type = ppSelectionSlides Then
        Set oSldR = ActiveWindow.Selection.SlideRange
        If oShift Then '遮羞布
            For Each oSld In oSldR
                SlideMask oSld
            Next
        Else '修边
            For Each oSld In oSldR
                For Each oShp In oSld.Shapes
                    ShapeTrim oSld, oShp
                Next
            Next
        End If
        Exit Sub
    End If
    
    Set oSld = ActiveWindow.View.slide
    If ActiveWindow.Selection.Type >= ppSelectionShapes Then
        If oShift Then '遮羞布
            SlideMask oSld
        Else '修边
            For Each oShp In ActiveWindow.Selection.ShapeRange
                ShapeTrim oSld, oShp, oCtrl
            Next
        End If
    End If
    Exit Sub
hexit: WriteLog "bt_ShapeTrim", Err.Number, Err.Description
End Sub

Function SlideMask(ByVal oSld As slide)
    On Error GoTo hexit
    Dim sWidth As Double, sHeight As Double
    Dim oShp As shape, oShp2 As shape
    
    sWidth = ActivePresentation.PageSetup.slideWidth
    sHeight = ActivePresentation.PageSetup.slideHeight
    oSld.Select
    Set oShp = oSld.Shapes.AddShape(msoShapeRectangle, 0, 0, sWidth, sHeight)
    oShp.name = "EdgeMask01"
    Set oShp2 = oSld.Shapes.AddShape(msoShapeRectangle, 1 - sWidth, 1 - sHeight, sWidth * 3, sHeight * 3)
    With oShp2
        .name = "EdgeMask02"
        .Fill.Solid
        .Fill.foreColor.RGB = getUIthemeRGB
        .line.Visible = msoFalse
    End With
    oShp2.Select msoTrue
    oShp.Select msoFalse
    ActiveWindow.Selection.ShapeRange.MergeShapes msoMergeSubtract, oShp2
    Exit Function
hexit: WriteLog "SlideMask", Err.Number, Err.Description
End Function

Function ShapeTrim(ByVal oSld As slide, ByVal oShp As shape, Optional ByVal oCtrl As Boolean = False)
    On Error GoTo hexit
    Dim sWidth As Double, sHeight As Double
    Dim oShp2 As shape
    oSld.Select
    sWidth = ActivePresentation.PageSetup.slideWidth
    sHeight = ActivePresentation.PageSetup.slideHeight

    If oCtrl Then
    Else
        If hasAnimation(oSld, oShp) Then Exit Function '有动画退出
        If IsShapeInSlide(oShp) Then Exit Function '不在图形内退出
    End If

    With oShp
        If .Type = msoPicture Or .Type = msoLinkedPicture Then
            ShapeBool oSld, oShp, sWidth, sHeight
        Else
            If .Type = msoAutoShape Or .Type = msoFreeform Then
                If .HasTextFrame Then
                    If .TextFrame.HasText Then '如果包含文字
                        If oCtrl Then ShapeBool oSld, oShp, sWidth, sHeight
                    Else
                        ShapeBool oSld, oShp, sWidth, sHeight
                    End If
                Else
                    ShapeBool oSld, oShp, sWidth, sHeight
                End If
            End If
        End If
    End With
    Exit Function
hexit: WriteLog "ShapeTrim", Err.Number, Err.Description
End Function

Public Function getUIthemeRGB() As Long
    On Error GoTo hexit
    Dim sh As Object, skeyPath As String, themeID As Integer
    Dim oRGB As Long
    skeyPath = "HKEY_CURRENT_USER\Software\Microsoft\Office\16.0\Common\UI Theme"
    Set sh = CreateObject(Class:="WScript.Shell")
    themeID = sh.RegRead(skeyPath)
    Set sh = Nothing
    Select Case themeID
        Case 0: oRGB = RGB(230, 230, 230) 'Colorful
        Case 3: oRGB = RGB(102, 102, 102)  'Dark Gray
        Case 4: oRGB = RGB(38, 38, 38)  'Black
        Case 5: oRGB = RGB(255, 255, 255)  'White
        Case 6: oRGB = RGB(38, 38, 38)  'Use system setting
    End Select
    getUIthemeRGB = oRGB
    Exit Function
hexit:
    getUIthemeRGB = RGB(255, 255, 255)
End Function

Function hasAnimation(oSld As slide, oShp As shape) As Boolean
    Dim oCount As Integer
    Dim i As Integer
    
    oCount = oSld.TimeLine.MainSequence.count
    If oCount <= 0 Then hasAnimation = False
    
    For i = 1 To oCount Step 1
        With oSld.TimeLine.MainSequence(i)
            If .shape.ID = oShp.ID Then
                hasAnimation = True
                Exit Function
            End If
        End With
    Next i
    hasAnimation = False
End Function

Function IsShapeInSlide(ByVal oShp As shape) As Boolean
    On Error GoTo hexit
    Dim sWidth As Double, sHeight As Double
    sWidth = ActivePresentation.PageSetup.slideWidth
    sHeight = ActivePresentation.PageSetup.slideHeight
    With oShp
        If .left >= 0 And .left + .width <= sWidth Then
            If .top >= 0 And .top + .height <= sHeight Then
                IsShapeInSlide = True
                Exit Function
            End If
        End If
    End With
    Exit Function
hexit: WriteLog "IsShapeInSlide", Err.Number, Err.Description
End Function

Function ShapeBool(ByVal oSld As slide, ByVal oShp As shape, ByVal sWidth As Double, ByVal sHeight As Double)
    On Error GoTo hexit
    Dim oShp2 As shape
    Set oShp2 = oSld.Shapes.AddShape(msoShapeRectangle, 0, 0, sWidth, sHeight)
    oShp.Select msoTrue
    oShp2.Select msoFalse
    ActiveWindow.Selection.ShapeRange.MergeShapes msoMergeIntersect, oShp
    Exit Function
hexit: WriteLog "ShapeBool", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAADNSURBVFhH7dexCsIwFIXhDG
'@thumb+ qXzt0c1K3tiyShj+xjOCm4+ABuCrWk5xQqBJU6JKnCvfDRobT5yZSoX5kFbGCbwA7W4A0Xv8ItgTscYAXPYdUDXCJn8AK4NaxzRVG4pmmcMSYYa+3wzPN8DDjC+wAuHmvqup4OYGmsKctyvoCu6yRAAiRAAiRAAi
'@thumb+ RAAv4kgAfIWFNV1XSA1nqoDa1t2+92gEdnlhI/CGH8V5ZlHwN4MRlfpnABL4B3NV6XTsC6mLjGHpbgDYtSeVl8plGqB6Pm7p66AcgKAAAAAElFTkSuQmCC
