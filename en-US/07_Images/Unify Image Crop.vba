'@id unify-image-crop
'@name Unify Image Crop
'@desc ShibaPPT - Unify Image Crop
'@author Xiaowan Briefing
'@icon mso:PictureCrop

Option Explicit
Option Base 0

Private Type StylePictureCrop
    Visible As Boolean
    left As Double
    top As Double
    width As Double
    height As Double
    PictureWidth As Double
    PictureHeight As Double
    CropLeft As Double
    CropTop As Double
    CropRight As Double
    CropBottom As Double
End Type

Sub bt_PictureCustomCrop()
    On Error GoTo hexit
    Dim oSld As slide, oShp As shape, oShpLast As shape, oShpR As ShapeRange
    Dim oCount&, i&
    Dim oPicture As StylePictureCrop
    If ActiveWindow.Selection.Type < ppSelectionShapes Then Exit Sub
    If ActiveWindow.Selection.ShapeRange.count < 2 Then Exit Sub
    
    Set oSld = ActiveWindow.Selection.SlideRange(1)
    Set oShpR = ActiveWindow.Selection.ShapeRange
    oCount = oShpR.count
    Set oShpLast = oShpR(oCount)
    
    With oShpLast
        If IsPictureFill(oShpLast) Then
            oPicture.Visible = True
            oPicture.left = .left
            oPicture.top = .top
            oPicture.width = .width
            oPicture.height = .height
            oPicture.PictureWidth = .PictureFormat.Crop.PictureWidth
            oPicture.PictureHeight = .PictureFormat.Crop.PictureHeight
            oPicture.CropLeft = .PictureFormat.CropLeft
            oPicture.CropTop = .PictureFormat.CropTop
            oPicture.CropRight = .PictureFormat.CropRight
            oPicture.CropBottom = .PictureFormat.CropBottom
        Else
            MsgBox "The last selected shape is not a picture"
            Exit Sub
        End If
    End With

    For i = 1 To oCount - 1 Step 1
        With oShpR(i)
            If oPicture.Visible And IsPictureFill(oShpR(i)) Then
                .Tags.add "tempLeft", .left
                .Tags.add "tempTop", .top
                If .Type = msoPicture Then
                    .left = oPicture.left
                    .top = oPicture.top
                End If
                .PictureFormat.Crop.PictureWidth = oPicture.PictureWidth
                .PictureFormat.Crop.PictureHeight = oPicture.PictureHeight
                .PictureFormat.Crop.PictureOffsetX = oShpLast.PictureFormat.Crop.PictureOffsetX
                .PictureFormat.Crop.PictureOffsetY = oShpLast.PictureFormat.Crop.PictureOffsetY
                
                If .Type = msoPicture Then
                    .PictureFormat.CropLeft = oPicture.CropLeft
                    .PictureFormat.CropTop = oPicture.CropTop
                    .PictureFormat.CropRight = oPicture.CropRight
                    .PictureFormat.CropBottom = oPicture.CropBottom
                End If

                .width = oPicture.width
                .height = oPicture.height
                .left = .Tags("tempLeft")
                .top = .Tags("tempTop")
                .Tags.Delete ("tempLeft")
                .Tags.Delete ("tempTop")
            End If
        End With
    Next

    Exit Sub
hexit: WriteLog "bt_PictureToShape", Err.Number, Err.Description
End Sub

Function IsPictureFill(ByVal oShp As shape) As Boolean
    On Error GoTo hexit
    With oShp
        If .Type = msoPicture Then
            IsPictureFill = True
            Exit Function
        End If
        
        If .Type = msoAutoShape Then
            If .Fill.Visible Then
                If .Fill.TextureType = 2 Then '图片填充
                    IsPictureFill = True
                    Exit Function
                End If
            End If
        End If
    End With
hexit:
    IsPictureFill = False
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
