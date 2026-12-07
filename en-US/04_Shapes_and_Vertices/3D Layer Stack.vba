'@id 3d-layer-stack
'@name 3D Layer Stack
'@desc Stack visible shapes on the current slide into separated 3D-ready image layers on a new slide.
'@author Xiaowan Briefing
'@icon data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAEAAAABACAYAAACqaXHeAAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAACxIAAAsSAdLdfvwAAAP6SURBVHhe7ZtBSBRRGMc301
'@icon+ wF106CiBqCyZ72kpElGgUipGuH6tJBhLoJexUMhAUPXtRLZJdOXjx5MFAQMYJAkDCkCCVwIZC8uMESbYp+/b/nvm30fcQszkwxM3/4gfx98973/dlxZt6sESIKNKIZJEQzSIhmkBDNICGaQUI0g4RsntZl0Anugw
'@icon+ cuMgBughhwRWKvovlHKXAA2PSKn+AJcFxir6J5osdAFVVdXU29vb00MDDgGj09PVRZWalDYPqAoxJ7Fc0TfQUUj8dpd3cXtvva2dmhlpYWHcBnLsJJYQmzV9GMRC7yeGZpaQmWd5qbm9MBMFeAY8L0Zq+iGYmU83
'@icon+ hmb28Plnfa3t7WzTO3gGPC9GavomkJIJvNwvJOfBrotcFt4JgwvdmraIYBhAGUFEAul6OJiQnq6Oig5ubmc9HQ0KCbZ76BzBk+gZfgKihJKNXsVTRLCCCTyVBbW5su2Evy4CGwLZRr9iqaNgM4Ojqi9vZ2XRAlk0
'@icon+ n1SZiamnKFyclJGh4eplgsptf8BeLAllCy2ato2gxgcXFRF0LT09MF131tbW1ZQ3gFbAmHmr2Kps0ARkdH1Zj6+no6Pj4uuN6IPwmFGreBLeEws1fRtBlAKpVSYxKJRMHxTnxKFGr8DmwJh5m9imYYQBiAKwEcHh
'@icon+ 6qh6vx8XF17Hno6upSawO+HE6f4Rm4By6BolCC2atouhDAxsaGerTW83rEF3ADKKEMs1fRdDgAvmzV1taqsQxvfDQ2Nop3guelqamJotFocS3wAySA3KtoOhxAX1+fGldWVqZuZvL5fOE37ujg4IBmZmaooqJCrQ
'@icon+ veArlX0XQwgP39fdU4j+Nrt5fS9ykFymCZvYqmgwGsr6+rMYzXu0tra2vFtUE5LLNX0XQwgNXVVTWG4Z+9FP/h1WuDMABYZq+iGQbwJ4DNzU1YsvwcwAXAz9o0NDQES5afA2A9B+rg/v5+mp2dpfn5+VPo67tfA6
'@icon+ gG74B1EhG/BsCqBCNgC1gnO4WfA7CqAvCrcisvQGACkMSPnmEAYQABDiANqK6uTu32SPJ7AHeAWiCdTuNQU34PgPUGqEU6OztpZGSExsbGigwODuoCfBtAHXgPrIuJ+DUAFu++PgWvwYcz8MakKsLPAfxN/I5fFR
'@icon+ EGEAYQBoDpvVMYwH8SAL+aUkUsLy9jeu9k3ZIH/ywAvk9QRfCNkZfit1B6bVDSixGnpXaWqqqqaGFhAUu4r5WVFaqpqdHNf+QiYJu9iqbz4tOg+LX71tZW6u7udo0zb6GPwF0g9yqa7oi//p4F1uLcJgceASWxV9
'@icon+ F0T1FwDfQD6b9GnCIJroMqUJTYq2QGCdEMEqIZJEQzSIhmkBDN4ECR31+UdEealm0tAAAAAElFTkSuQmCC

Option Explicit
Option Base 0

Sub bt_ThreeDLayer()
    On Error GoTo hexit
    Dim pptLayout As CustomLayout
    Dim oSld As SlideRange
    Dim bSld As slide
    Dim aSld As slide
    Dim oShp As shape
    Dim bShp As shape
    Dim oPath_Dir As String
    Dim oPath_Name As String
    Dim oPath_Full As String
    
    Dim pWidth As Double
    Dim pHeight As Double
    Dim sWidth As Double
    Dim sHeight As Double
    
    Dim shapeName As String
    
    Dim sCount As Integer
    Dim s As Integer
    
    ' 幻灯片尺寸
    With ActivePresentation.PageSetup
        sWidth = .slideWidth
        sHeight = .slideHeight
    End With
    
    Set aSld = ActiveWindow.Selection.SlideRange(1)
    If aSld.Shapes.count = 0 Then
        MsgBox "The slide is empty."
        Exit Sub
    End If
    aSld.Copy
    DoEvents
    Set oSld = ActivePresentation.Slides.Paste
    oSld.MoveTo aSld.slideIndex + 1
    Set pptLayout = ActiveWindow.Selection.SlideRange(1).CustomLayout
    
    Set bSld = ActivePresentation.Slides.AddSlide(aSld.slideIndex + 1, pptLayout)
    bSld.FollowMasterBackground = msoFalse
    bSld.Background.Fill.foreColor.RGB = RGB(0, 0, 0)
    
    oPath_Dir = Environ("Temp") & "\" '保存位置
    
    For Each oShp In oSld.Shapes
        With oShp
            If .Tags("Name") = "" Then
                .Tags.add "Name", .name
            End If
            .name = .ID
        End With
    Next
    
    For s = oSld.Shapes.count To 1 Step -1
        With oSld.Shapes(s)
            If .Tags("Name") <> "" Then
                shapeName = .Tags("Name")
            Else
                shapeName = .name
            End If
            
            '如果图层显示
            If .Visible = msoTrue Then
                With oSld.Shapes.AddShape(msoShapeRectangle, 0, 0, sWidth, sHeight)
                    .name = "Rect" & s
                    .Fill.Visible = msoFalse
                    .Fill.transparency = 1
                    .Fill.foreColor.RGB = RGB(255, 255, 255)
                    
                    .line.transparency = 0.5
                    .line.foreColor.RGB = RGB(128, 128, 128)
                    
                    ' 组合图片
                    With oSld.Shapes.Range(Array(.name, oSld.Shapes(s).name)).group
                        .name = shapeName
                        shapeName = shapeName & "_" & .ZOrderPosition
                        oPath_Full = oPath_Dir & shapeName & ".png"
                        .Export oPath_Full, ppShapeFormatPNG
                        
                        'Debug.Print oPath_Full
                        ' 幻灯片2添加图片
                        If IsFileExists(oPath_Full) Then
                            With bSld.Shapes.AddPicture(oPath_Full, msoFalse, msoTrue, _
                                    (sWidth - sWidth * 0.6) / 2, _
                                    (sHeight - sHeight * 0.6) / 2, _
                                    sWidth * 0.6, _
                                    sHeight * 0.6)
                                
                                .ZOrder msoSendToBack
                                .ThreeD.RotationX = 26
                                .ThreeD.RotationY = 18
                                .ThreeD.Depth = 8
                                .line.Visible = msoTrue
                                .line.foreColor.RGB = RGB(128, 128, 128)
                                
                            End With
                        End If
                    End With
                End With
                
            End If
            
        End With
    Next
    bSld.Select
    oSld.Delete
    
hexit:
End Sub

Public Function IsFileExists(ByVal strFileName As String) As Boolean
    #If Mac Then
    #Else
        
        If Dir(strFileName, 16) <> "" Then
            IsFileExists = True
        Else
            IsFileExists = False
        End If
    #End If
End Function

