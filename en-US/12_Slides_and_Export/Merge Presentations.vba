'@id merge-presentations
'@name Merge Presentations
'@desc Merges all PowerPoint presentations from a selected folder into one presentation.
'@author Xiaowan Briefing
'@icon mso:ObjectPictureFill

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

Sub bt_MergePre()
    On Error GoTo hexit
    MergeAllPptFromSelectFolder
    
    
    Exit Sub
    Dim pic As String
    Dim oDirPath As String
    Dim oCount As Integer
    Dim arrPath As Variant
    Dim arrPathCount As Long
    Dim tempPaths As String
    Dim i As Integer
    Dim fd As fileDialog, it
    Dim oMod As Integer
    Dim opptxPath As String
    
    Dim oShift As Boolean
    Dim oCtrl As Boolean
    Dim oAlt As Boolean
    If isShiftPressed Then oShift = True
    If isCtrlPressed Then oCtrl = True
    If IsAltPressed Then oAlt = True
    
    Set fd = Application.fileDialog(msoFileDialogFilePicker)
    With fd
        .Filters.add "pptx", "*.pptx; *.pptm *.ppt", 1
        .AllowMultiSelect = True
        .title = "Select PPT Files"
        If .Show = -1 Then
            For Each it In .SelectedItems
                tempPaths = tempPaths & "|" & it
            Next
        Else
            Exit Sub
        End If
        arrPath = Split(tempPaths, "|")
    End With
    For i = 1 To UBound(arrPath) Step 1
        Debug.Print arrPath(i)
        opptxPath = arrPath(i)
        ImportFromPPT2 opptxPath, 1, 2
    Next
    
    Exit Sub
hexit:     WriteLog "bt_MergePre", Err.Number, Err.Description
End Sub

Sub MergeAllPptFromSelectFolder()
    ' ScreenUpdating(FindWindowHandle(Application)) = False
    Dim SrcDir As String, SrcFile As String
    SrcDir = PickDir()
    If SrcDir = "" Then Exit Sub
    SrcFile = Dir(SrcDir & "\*.pptx")
    Debug.Print SrcFile
    Do While SrcFile <> ""
        ImportFromPPT SrcDir + "\" + SrcFile, 1, 2
        SrcFile = Dir()
        Debug.Print "while: " & SrcFile
    Loop
    'ScreenUpdating(FindWindowHandle(Application)) = True 'or False
End Sub

Private Sub ImportFromPPT2(FileName As String, SlideFrom As Long, SlideTo As Long)
    On Error GoTo hexit
    Dim SrcPPT As presentation, SrcSld As slide, idx As Long, SldCnt As Long
    Dim bMasterShapes  As Boolean
    Dim i As Long
    Dim j As Long
    Set SrcPPT = Presentations.Open(FileName, , , msoFalse)
    SldCnt = SrcPPT.Slides.count
    
    If SlideFrom > SldCnt Then Exit Sub
    If SlideTo > SldCnt Then SlideTo = SldCnt
    
    
    
    For idx = SlideFrom To SlideTo Step 1
        Set SrcSld = SrcPPT.Slides(idx)
        For i = 1 To SrcPPT.Designs.count
            For j = SrcPPT.Designs(i).slideMaster.CustomLayouts.count To 1 Step -1
                SrcPPT.Designs(i).slideMaster.CustomLayouts(j).Delete
            Next
        Next i
        
        SrcSld.Copy
        
        With ActivePresentation.Slides.Paste
            .Design = SrcSld.Design
            .ColorScheme = SrcSld.ColorScheme
            ' if slide is not following its master (design, color scheme)
            ' we must collect all bits & pieces from the slide itself
            
            ' >>>>>>>>>>>>>>>>>>>>
            
            If SrcSld.FollowMasterBackground = False Then
                .FollowMasterBackground = False
                .Background.Fill.Visible = SrcSld.Background.Fill.Visible
                .Background.Fill.foreColor = SrcSld.Background.Fill.foreColor
                .Background.Fill.backColor = SrcSld.Background.Fill.backColor
                
                ' inspect the FillType object
                Select Case SrcSld.Background.Fill.Type
                    Case Is = msoFillTextured
                        Select Case SrcSld.Background.Fill.TextureType
                            Case Is = msoTexturePreset
                                .Background.Fill.PresetTextured (SrcSld.Background.Fill.PresetTexture)
                            Case Is = msoTextureUserDefined
                                ' TextureName gives a filename w/o path
                                ' not implemented, see picture handling
                        End Select
                        
                    Case Is = msoFillSolid
                        .Background.Fill.transparency = 0#
                        .Background.Fill.Solid
                        
                    Case Is = msoFillPicture
                        ' picture cannot be copied directly, need to export and re-import slide image
                        If SrcSld.Shapes.count > 0 Then SrcSld.Shapes.Range.Visible = False
                        bMasterShapes = SrcSld.DisplayMasterShapes
                        
                        SrcSld.DisplayMasterShapes = False
                        SrcSld.Export SrcPPT.path & SrcSld.SlideID & ".png", "PNG"
                        
                        .Background.Fill.UserPicture SrcPPT.path & SrcSld.SlideID & ".png"
                        Kill (SrcPPT.path & SrcSld.SlideID & ".png")
                        
                        SrcSld.DisplayMasterShapes = bMasterShapes
                        If SrcSld.Shapes.count > 0 Then SrcSld.Shapes.Range.Visible = True
                        
                    Case Is = msoFillPatterned
                        .Background.Fill.Patterned (SrcSld.Background.Fill.Pattern)
                        
                    Case Is = msoFillGradient
                        
                        ' inspect gradient type
                        Select Case SrcSld.Background.Fill.GradientColorType
                            'Case Is = msoGradientTwoColors
                            '   .Background.Fill.TwoColorGradient
                            '     SrcSld.Background.Fill.GradientStyle
                            '   SrcSld.Background.Fill.GradientVariant
                            Case Is = msoGradientPresetColors
                                .Background.Fill.PresetGradient _
                                    SrcSld.Background.Fill.GradientStyle, _
                                    SrcSld.Background.Fill.GradientVariant, _
                                    SrcSld.Background.Fill.PresetGradientType
                            Case Is = msoGradientOneColor
                                .Background.Fill.OneColorGradient _
                                    SrcSld.Background.Fill.GradientStyle, _
                                    SrcSld.Background.Fill.GradientVariant, _
                                    SrcSld.Background.Fill.GradientDegree
                        End Select
                        
                    Case Is = msoFillBackground
                        ' Only shapes - we shouldn't come here
                End Select
            End If
            
            ' >>>>>>>>>>>>>>>>>>>>
            
        End With
    Next idx
    Exit Sub
hexit:     WriteLog "ImportFromPPT2", Err.Number, Err.Description
End Sub

Private Function PickDir() As String
    Dim fd As fileDialog
    PickDir = ""
    Set fd = Application.fileDialog(msoFileDialogFolderPicker)
    With fd
        .title = "Select a Folder"
        .AllowMultiSelect = False
        .Show
        If .SelectedItems.count <> 0 Then
            PickDir = .SelectedItems(1)
        End If
    End With
End Function

Private Sub ImportFromPPT(FileName As String, SlideFrom As Long, SlideTo As Long)
    Dim SrcPPT As presentation, srcSlide As slide, idx As Long, SldCnt As Long
    Dim i As Long
    Dim bMasterShapes As Boolean
    ActivePresentation.Slides.InsertFromFile FileName, 0
    Set SrcPPT = Presentations.Open(FileName, , , msoFalse)
    SldCnt = SrcPPT.Slides.count
    i = 1
    For Each srcSlide In SrcPPT.Slides
        Debug.Print "i = " & i
        ' Copy from: https://stackoverflow.com/questions/5316459/programmatically-combine-slides-from-multiple-presentations-into-a-single-presen
        ActivePresentation.Slides(i).Design = srcSlide.Design
        ActivePresentation.Slides(i).ColorScheme = srcSlide.ColorScheme
        i = i + 1
    Next
    SrcPPT.Close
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAL2SURBVFhH7ZffT1JhHMb9C/
'@thumb+ pHnDnvmJuWmzPTtWptNbvtyru20lJALculpiK2bopsOi+1pkj+wIGBB1FrubCRlog6awiUqSDC4em873mZRvySPKytHvbs7Lzf9+X5fL97b07WX6G8vLwTMpmsMDs7uzAnJ6dASufm5p7Kz88/yaJFkXCNRgOTyQ
'@thumb+ SDwSCZjUYjzGYzFArFJIsWRTq3WCzIlFQq1a8AZDSELlNqb283sGhRxw4Q5hHc2UBwexXhkJ8tHkhSgHAogN2VEXhnGuGZrscPex9Cfi+ripIUILD5Dm5OAQ9XA49Fjk1zNXYcw6wqSlIA36oebnOV0H0dtXuqGl
'@thumb+ sLT1lVlLQTcNuEYKUQfFuYQi0F2HWOsKooae8AH4Rv3QDvmxZ4Z5uwvdQPPrDFqqIkBYgo5Pcg5HNRoGhlBCCR/gOkBeALhGBb8eLj+nfw4TBbTU9HBvDtBaEefI/SOh3ON45igHOwyoH2gzzsa9+w6tpmK/F1JA
'@thumb+ DSeST8bL0OZ4Tnxfuj0M052Q4gGOLRPW7HlWY9rnUaYVr4wiqxlTLALu3cRsPLGl7h3N0RagJxqWkMY2/XEBZ+vYZFlApwJUodihVaVLRMYOrDV/YvvyslAF8giE7W+eHwwxCXH4xDO+PE4+EF+h7ZV6IcFiD0MM
'@thumb+ eBSAogdh4/PGIK0TyO/qllPNLaUC7sjYaINYmEAOTCJeo82gTiauuEcDFFiLKG5JOICWB6PYl9HkcKj5hAVLTq8cLiSGkSMQGsnAlOzz49SG57dEgypzIJi91FATo6OmIDfHbt0YPld1Lv/rATTaKoZgjy3jkKoF
'@thumb+ LFAVje3KPh6QIQx5tEsVyL2p4kAJ9cfhTVDlGTA+m64NYgLtwbRZ9xCQ8H5imU7MZL3HxmjQ8wzZnh2uFR0zNLLe/9M1d1W9HcP495hxfPJxZx/YkFGv1ibADhc+k0x3G0mAm1tbVZWbQo8q2mVCqNarXaSOiO0+
'@thumb+ TGqwSr2XtXV5epsrJSxaL/eWVl/QR9WqM+6E/ijgAAAABJRU5ErkJggg==
