'@id export-selected-slides-video
'@name Export Selected Slides to Video
'@desc Exports only the currently selected slides as an MP4 video file.
'@author Xiaowan Briefing
'@icon mso:VideoInsert

Option Explicit
Option Base 0

Sub bt_ExportSelectSlideMp4()
    On Error GoTo hexit
    Dim oCount As Long, sCount As Long, i As Long
    Dim oShp As slide
    Dim PathSave As String, FileName As String
    
    oCount = ActivePresentation.Slides.count
    sCount = ActiveWindow.Selection.SlideRange.count
    
    ' 保存幻灯片显示属性
    For i = 1 To oCount Step 1
        With ActivePresentation.Slides(i)
            .Tags.Delete ("hidden")
            .Tags.add "hidden", .SlideShowTransition.Hidden
            ' Debug.Print .SlideShowTransition.Hidden ' 是否隐藏幻灯片 0, msoFalse 显示   |  -1, msoTrue 隐藏
        End With
    Next i
    
    '隐藏所有幻灯片
    For Each oShp In ActivePresentation.Slides
        oShp.SlideShowTransition.Hidden = msoTrue
    Next
    
    '显示所选幻灯片
    For Each oShp In ActiveWindow.Selection.SlideRange
        oShp.SlideShowTransition.Hidden = msoFalse
    Next
    
    FileName = GetFileName(ActivePresentation.FullName)
    PathSave = GetSaveFilePath("Save Video Location", "*.mp4", FileName)
    If PathSave <> "" Then
        ActivePresentation.CreateVideo PathSave, False, 5, 1080, 25 ' 分辨率 帧速率
    End If
    
    '还原所有幻灯片
    For i = 1 To oCount Step 1
        With ActivePresentation.Slides(i)
            .SlideShowTransition.Hidden = .Tags("hidden")
            .Tags.Delete ("hidden")
        End With
    Next i
    Exit Sub
hexit:     WriteLog "bt_ExportSelectSlideMp4", Err.Number, Err.Description
End Sub

Public Function GetFileName(oFileName As String) As String
    Dim count As Long
    count = InStrRev(oFileName, ".") - 1
    GetFileName = left(oFileName, count)
End Function

Public Function GetSaveFilePath(otitle As String, oFilter As String, oFileName) As String
    'https://wellsr.com/vba/2018/excel/vba-save-as-dialog-with-msofiledialogsaveas/
    Dim oFD As fileDialog
    Dim i As Long
    Dim oFilterIndex As Long
    Set oFD = Application.fileDialog(msoFileDialogSaveAs)
    With oFD
        .title = otitle
        .AllowMultiSelect = False
        For i = 1 To .Filters.count
            If oFilter = .Filters(i).Extensions Then
                oFilterIndex = i
                Exit For
            End If
            'Debug.Print i & ":" & .Filters(i).Description
            'Debug.Print i & ":" & .Filters(i).Extensions
        Next i
        If oFilterIndex = 0 Then
            GetSaveFilePath = ""
            Exit Function
        End If
        .FilterIndex = oFilterIndex
        .InitialView = msoFileDialogViewList
        .ButtonName = "Save"
        .InitialFileName = oFileName
    End With
    
    If oFD.Show <> 0 Then
        GetSaveFilePath = oFD.SelectedItems(1)
        'oFD.Execute
    Else
        GetSaveFilePath = ""
    End If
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAFOSURBVFhH7Za/aoNQFId9mq
'@thumb+ 59jgytm6AQ+wbJUAguKsGhEtAmg7g6WFGqLg4ZA3kC/2DIMyRxiFnE5fQqdygFsXBbKPR+y70/0Hs+znIOQ6F8hWXZe1EUH3ien3AcN+nO6XTanyRZEIRHxB0uM4xt2+9VVcHpdILlcgmbzQbO5zNxvlwuoGmagc
'@thumb+ sME4bhG2AURQHLsnAiz0hGx2WGQR+5x+MR0jQFwzAAdQTyPCfKRVHA4XAAVVVfcJlhHMdx67qG6/UKbdtC0zT9nTR3b+q6Pi7g+76LO/bjmKY5LuB5HhWgAlSAClCBfy7wm8NovV6PC3zeB3a7Hez3e8iyjCh3+0
'@thumb+ FZlt/fB263Wz/DF4sFrFarfpaT5u5NdB8XCIIgxh3rf0ZCOJFn1N1XXGYYWZaf4zjeot0wmc1miSRJCcoJaY6iaDufz59wGQrlr8AwH6M4jc9OjUJaAAAAAElFTkSuQmCC
