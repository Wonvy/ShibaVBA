'@id crop-to-slide
'@name Crop to Slide
'@desc Supports plain pictures only. [Click] Enter full-slide crop mode. [Shift+Click] Crop the picture to the slide bounds while keeping the image position and scale unchanged.
'@author Xiaowan Briefing
'@icon mso:PictureCrop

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

Sub bt_CropFull()
    On Error GoTo hexit
    Dim aShp As shape
    Dim cshp As ShapeRange
    Dim oSld As Object
    Dim sWidth As Double
    Dim sHeight As Double
    Dim oScaleWidth As Double
    Dim oScaleHeight As Double
    Dim pWidth As Double
    Dim pHeight As Double
    Dim oShift As Boolean
    
    If isShiftPressed Then oShift = True
    
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then
        MsgBox "This feature only supports pictures"
        Exit Sub
    End If
    
    
    ' 幻灯片尺寸
    With ActivePresentation.PageSetup
        sWidth = .slideWidth
        sHeight = .slideHeight
    End With
    
    Set oSld = ActiveWindow.View.slide
    Set aShp = ActiveWindow.Selection.ShapeRange(1)
    If aShp.Type <> msoPicture Then
        MsgBox "This feature only supports pictures!"
        Exit Sub
    End If
    
    ' 还原图片原始大小并删除
    
    Set cshp = aShp.Duplicate
    With cshp
        .Visible = msoFalse
        .ScaleWidth 1, msoTrue
        .ScaleHeight 1, msoTrue
        pWidth = .PictureFormat.Crop.PictureWidth
        pHeight = .PictureFormat.Crop.PictureHeight
        .Delete
    End With
    
    ' 缩放比例
    oScaleWidth = aShp.PictureFormat.Crop.PictureWidth / pWidth
    oScaleHeight = aShp.PictureFormat.Crop.PictureHeight / pHeight
    
    With aShp.PictureFormat
        .CropLeft = .CropLeft - aShp.left / oScaleWidth
        .CropRight = .CropRight - (sWidth - aShp.left - aShp.width) / oScaleWidth
        .CropTop = .CropTop - aShp.top / oScaleHeight
        .CropBottom = .CropBottom - (sHeight - aShp.top - aShp.height) / oScaleHeight
    End With
    If oShift = True Then
    Else
        Application.CommandBars.ExecuteMso "PictureFillCrop"
    End If
    Exit Sub
hexit:     WriteLog "bt_CropFull", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAATKSURBVFhH7VdtTFtlFO7UTU
'@thumb+ 1mMuP2RyNmf5S4mMgfPsuX0MKg5duQOrEkJYHI99eg2DFWCt2gBSzZMj9aHanLagVK6Sg6/+ii/HDgQDLU+GeZf3RMh6Eio/R4zuXtXjIYuQ3gL5/k5N5z7pt7nve95z3vcyX/I4j29va3PR7PxcHBQXso5nK57A
'@thumb+ 6H46JGo4nNycmRZWZmShMTE1/C+2PR0dHPZmdnq2Qy2ZGMjIzIrKwspVQqPZycnPwyS8vhdDpdsA00NDSo4+PjH42IiHgsNzf3kbS0tH342j10pThZeHj43piYmP0pKSmvrmVdB5oNe9eWCPiX4N7dnyGw4mMRAJ
'@thumb+ /PRwRU7FVbIj8//2BBQUERcznEEAisLsNfNz6G21/XwsLs+wIZwuLiomgCmHxvZGTkc8zlEENgdfku3Jk4Abev1sD8ty3gX5oX4qEQoBXIy8t7k7kc4j5BAP7+9Sv4Y7ILfDev0JII0VAIKBSKJ9PT019hLofYGh
'@thumb+ DAEgcRCgGlUrkfSUQzlyMkAg8gxBp4GndJDnM5HiSw4l+FDz+fg4++/AlWAwEWBZhfwF2Az9YjFAJhYWH74uLinmcux3oClLx76DpIj4+gueGsZ1aIT/z4G7x++goYHFPwzz2/ECOEQgBnfwhXQcNcDicjsOIPCM
'@thumb+ mTtKOgODUOmae8kPKOB97z3oAzn62RSmx2g+HS5H0SoRDAhvQ4NqLDzOUYHXEJBEzD05DUQsm9oNSPC0Yk5CcuCwROfnINZLrLSGJUILGyGgD/8hLUiiSgUqkOYHtWMJfDM+qyD1y9JcycEgaTBy2jzSuYeXgGTt
'@thumb+ qDJNzQNfQDzP+5ADqtVhQB3IJP4S5IYC6Hwzlorx+4ji8e25A8aJzE9P2VSGoZA5t3Gs6Z9aIIREVFPZGamhrOXI6hIZe9wT4LCdoxkLWOb2pytBSdF15D63DOgHbgGsQ2e6F3+Hv4oK9DFAHqhGhvMZfjwoWBQc
'@thumb+ 93t8AyPAlnR6Yebu4psLjWxnwzcxOs47MwPjEHel2Tmr1qSzz0LNBo1LHnzR3HzuNSirFzXXqVUa8T7k2drW9kFxa+wF61JbAIn9n0LJDL5ansdtexqSAhJUNigrm7guLiYkVbW9ulkpKSja0YWb1ISoa5u4Kysr
'@thumb+ LjNpsNqqqqzrAQB2k4JqN2BKgDD9GMUSsexevRoqIieWVlpa2npweqq6s/VavVaRjnn50EJF72rHnbByU3GAxgNBrBZDJBd3e3cN/a2gqdnZ1ARFAIAxsukWBlqnZyBWjWlFCn0/2O54QbzdXc3DxHybVa7S9NTU
'@thumb+ 3u+vp6BxsuLNmRnawBIkAzr62tdbOQpLS0tKa/vx/Ky8v1LMRBup2kM3O3jcLCQqnZbAac5TALEYFyIoA10MlCHCiVsnaCAH37urq6Riw4K30CWnaccT1Wfg3Gx3p7e2kXGNlwDvpjoZ8G6tX0A4H1cJAEJGk4kl
'@thumb+ FUHyQm6DzHnnGATjU6WNaPJx9n/IXVahWKLFhwFotFMEpO14qKindZWg7qTvTHQgcF9Wpql6ReSUCShiMZhVcNiQk6z+lIpVNt/XiqI2oy+N1P01YLFhwm7KBZk+EzE21Blnb3gKuW0NfXRzXgYaH/FtRkcBfcaW
'@thumb+ xs5FttAySSfwG09anhc9KjiwAAAABJRU5ErkJggg==
