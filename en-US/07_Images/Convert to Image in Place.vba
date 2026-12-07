'@id convert-to-image-in-place
'@name Convert to Image in Place
'@desc Convert shapes to images with restore support. [Click] Convert selected shapes into a PNG image and hide the originals. [Shift+Click] Restore the original shapes and delete the converted image. [Ctrl+Click] Show and select the backed-up original shapes.
'@author Xiaowan Briefing
'@icon mso:PictureButtonControl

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

Sub bt_ToPicture()
    On Error GoTo hexit
    
    Dim oSld As Object
    Dim oShp As shape
    Dim oShpR As ShapeRange
    Dim oTop, oleft As Double
    Dim newShape As shape
    Dim i As Long
    Dim oShift As Boolean, oCtrl As Boolean, oAlt As Boolean
    Dim tempShape As shape
    
    Set oSld = ActiveWindow.View.slide
    If ActiveWindow.Selection.Type < 2 Then Exit Sub
    Set oShpR = ActiveWindow.Selection.ShapeRange
    
    ' 检测按键状态
    If isShiftPressed Then oShift = True
    If isCtrlPressed Then oCtrl = True
    If IsAltPressed Then oAlt = True
    
    ' 检查是否按Shift键（恢复模式）
    If oShift Then
        ' Shift+点击模式：恢复原始图形
        If oShpR.count = 1 Then
            ' 检查选中的是否是转换后的图片
            If oShpR(1).Tags("ConvertedFromShapes") = "1" Then
                Dim originalShape As shape
                Dim found As Boolean
                found = False
                
                ' 查找对应的原始图形
                For Each oShp In oSld.Shapes
                    If oShp.Tags("ConvertedID") = oShpR(1).Tags("ConvertedID") And oShp.Tags("ConvertedToPicture") = "1" Then
                        Set originalShape = oShp
                        found = True
                        Exit For
                    End If
                Next oShp
                
                If found Then
                    ' 显示原始图形并移动到当前位置
                    originalShape.Visible = True
                    originalShape.left = oShpR(1).left
                    originalShape.top = oShpR(1).top
                    
                    Dim tgtZ As Long
                    tgtZ = CLng(originalShape.Tags("ConvertedZ"))
                    
                    originalShape.ZOrder msoBringToFront
                    Do While originalShape.ZOrderPosition > tgtZ
                        originalShape.ZOrder msoSendBackward
                    Loop
                    
                    ' 删除BAK_前缀
                    If left(originalShape.name, 4) = "BAK_" Then
                        originalShape.name = Mid(originalShape.name, 5)
                    End If
                    
                    ' 删除当前图片
                    oShpR(1).Delete
                    
                    ' 选中恢复的图形
                    originalShape.Select
                    
                    'MsgBox "已恢复原始图形！", vbInformation
                Else
                    MsgBox "No matching original shape found!", vbExclamation
                End If
            Else
                MsgBox "Please select a converted picture to restore!", vbExclamation
            End If
        Else
            MsgBox "Please select a shape to restore!", vbExclamation
        End If
        Exit Sub
    End If
    
    ' 检查是否按Ctrl键（显示备份模式）
    If oCtrl Then
        ' Ctrl+点击模式：显示并选择备份的原始图形
        If oShpR.count = 1 Then
            Dim backupShape As shape
            Dim backupFound As Boolean
            backupFound = False
            
            ' 查找对应的备份原始图形（ConvertedToPicture标记的图形）
            For Each oShp In oSld.Shapes
                If oShp.Tags("ConvertedID") = oShpR(1).Tags("ConvertedID") And oShp.Tags("ConvertedToPicture") = "1" Then
                    Set backupShape = oShp
                    backupFound = True
                    Exit For
                End If
            Next oShp
            
            If backupFound Then
                ' 如果备份图形不可见，则显示它
                If Not backupShape.Visible Then
                    backupShape.Visible = True
                End If
                
                ' 选中备份图形
                backupShape.Select
                
                'MsgBox "已显示并选中备份图形！", vbInformation
            Else
                MsgBox "No matching backup shape found!", vbExclamation
            End If
        Else
            MsgBox "Please select a shape to show its backup!", vbExclamation
        End If
        Exit Sub
    End If
    
    ' 正常模式：转换为图片
    ' 检查是否只选择了一个图形
    If oShpR.count > 1 Then
        MsgBox "Please select only one shape to convert!", vbExclamation
        Exit Sub
    End If
    
    Dim selectedShape As shape
    Set selectedShape = oShpR(1)
    
    ' 调试信息：显示当前图形的标记状态
    Dim debugMsg As String
    debugMsg = "Checking shape: " & selectedShape.name & vbCrLf
    debugMsg = debugMsg & "ConvertedToPicture tag: " & selectedShape.Tags("ConvertedToPicture") & vbCrLf
    debugMsg = debugMsg & "ConvertedFromShapes tag: " & selectedShape.Tags("ConvertedFromShapes") & vbCrLf
    debugMsg = debugMsg & "ConvertedID tag: " & selectedShape.Tags("ConvertedID") & vbCrLf
    'MsgBox debugMsg, vbInformation, "调试信息"
    
    ' 检查图形类型和标记
    Dim isOriginalShape As Boolean, isConvertedPicture As Boolean
    isOriginalShape = (selectedShape.Tags("ConvertedToPicture") = "1")
    isConvertedPicture = (selectedShape.Tags("ConvertedFromShapes") = "1")
    
    If isOriginalShape Then
        ' 选中的是原始图形，检查是否已经转换过
        Dim pictureExists As Boolean
        pictureExists = False
        Dim convertedID As String
        convertedID = selectedShape.Tags("ConvertedID")
        
        ' 调试信息
        Debug.Print "Original shape check: " & selectedShape.name
        Debug.Print "ConvertedID: " & convertedID
        
        If convertedID <> "" Then
            ' 查找对应的图片
            Debug.Print "Searching for matching picture, ConvertedID: " & convertedID
            For Each tempShape In oSld.Shapes
                Debug.Print "Checking shape: " & tempShape.name & " - ConvertedID: " & tempShape.Tags("ConvertedID") & " - ConvertedFromShapes: " & tempShape.Tags("ConvertedFromShapes")
                If tempShape.Tags("ConvertedID") = convertedID And tempShape.Tags("ConvertedFromShapes") = "1" And tempShape.name <> selectedShape.name Then
                    pictureExists = True
                    Debug.Print "Found matching picture: " & tempShape.name
                    Exit For
                End If
            Next tempShape
        End If
        
        Debug.Print "pictureExists: " & pictureExists
        
        If pictureExists Then
            ' 如果已经转换过且图片存在，继续隐藏原始图形，并选中对应的图片
            selectedShape.Visible = False
            
            ' 查找并选中对应的图片
            Dim existingPicture As shape
            Dim pictureFound As Boolean
            pictureFound = False
            
            For Each tempShape In oSld.Shapes
                If tempShape.Tags("ConvertedID") = selectedShape.Tags("ConvertedID") And tempShape.Tags("ConvertedFromShapes") = "1" And tempShape.name <> selectedShape.name Then
                    Set existingPicture = tempShape
                    pictureFound = True
                    Exit For
                End If
            Next tempShape
            
            If pictureFound Then
                existingPicture.Select
            End If
            
            'MsgBox "图形已经转换过，已继续隐藏原始图形！", vbInformation
            Exit Sub
        Else
            ' 对应的图片不存在，清除旧标记，允许重新转换
            ' 注意：此时原始图形保持可见状态，不会被隐藏
            Debug.Print "Cleared tag; shape remains visible"
            selectedShape.Tags.Delete "ConvertedToPicture"
            selectedShape.Tags.Delete "ConvertedID"
            'MsgBox "已清除旧标记，允许重新转换", vbInformation
            ' 清除标记后继续执行转换逻辑
        End If
    ElseIf isConvertedPicture Then
        ' 选中的是转换后的图片，查找并隐藏对应的备份图形
        
        
        backupFound = False
        Dim currentConvertedID As String
        currentConvertedID = selectedShape.Tags("ConvertedID")
        
        If currentConvertedID <> "" Then
            ' 查找对应的备份图形
            For Each tempShape In oSld.Shapes
                If tempShape.Tags("ConvertedID") = currentConvertedID And tempShape.Tags("ConvertedToPicture") = "1" Then
                    Set backupShape = tempShape
                    backupFound = True
                    Exit For
                End If
            Next tempShape
        End If
        
        If backupFound Then
            ' 隐藏备份图形
            backupShape.Visible = False
            'MsgBox "已隐藏对应的备份图形！", vbInformation
        Else
            ' 未找到备份图形，清除标记
            selectedShape.Tags.Delete "ConvertedFromShapes"
            selectedShape.Tags.Delete "ConvertedID"
            'MsgBox "未找到备份图形，已清除标记！", vbInformation
        End If
        Exit Sub
    Else
        'MsgBox "图形没有转换标记，可以转换", vbInformation
    End If
    
    ' 生成唯一标记ID
    Dim uniqueID As String
    uniqueID = Format(Now, "yyyymmddhhnnss") & "_" & Int(Rnd() * 10000)
    
    ' 复制并粘贴为图片
    selectedShape.Copy
    DoEvents
    
    ' 使用更安全的粘贴方式
    Dim pastedShape As shape
    Set pastedShape = oSld.Shapes.PasteSpecial(ppPastePNG).item(1)
    
    ' 设置新图片的位置
    With pastedShape
        .left = selectedShape.left
        .top = selectedShape.top
        .name = selectedShape.name  ' 保持原有名称
        Set newShape = pastedShape
    End With
    
    ' 记录原始层级
    Dim zPos As Long
    zPos = selectedShape.ZOrderPosition
    
    ' 把新图片放回原层级
    pastedShape.ZOrder msoBringToFront
    Do While pastedShape.ZOrderPosition > zPos
        pastedShape.ZOrder msoSendBackward
    Loop
    
    ' 给原图和新图都打上 ZOrder 标记
    selectedShape.Tags.add "ConvertedZ", CStr(zPos)
    pastedShape.Tags.add "ConvertedZ", CStr(zPos)
    
    ' 隐藏原始图形并添加标记
    With selectedShape
        .Visible = False
        .name = "BAK_" & .name
        .Tags.add "ConvertedToPicture", "1"
        .Tags.add "ConvertedID", uniqueID
    End With
    
    ' 为新图片添加反向标记
    newShape.Tags.add "ConvertedFromShapes", "1"
    newShape.Tags.add "ConvertedID", uniqueID
    
    'MsgBox "已转换为图片，原始图形已隐藏！" & vbCrLf & "按Shift+点击图片可恢复原始图形。", vbInformation
    Exit Sub
    
hexit:
    WriteLog "bt_ToPicture", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAARnSURBVFhH1ZdtTFtVGMchJt
'@thumb+ OQSDQSs2mkSbcwQ/ZJsxkjOOc0xKGGiAmZRCAY4AMDgpujZZhZs4RAJJEQUZOFsEReyltb2wJrb6Ht+kJfoXRApZs1JduqfoAxXgoCj8+5vXellrFeNhv9J/+kz0n7PL9zznPPuU34XyotLe0An88/mJKSwudq8r
'@thumb+ v09PSXmFTclZWVldbZ2Xl7cnIyODExscrVbrc7KBaLpzDVvlBGjsrOzn5Fp9PdhUeQzWbzYSruANXV1UcyMjKO6fV6C5ProdoMLsKiVwn3fqVg668gPWY2m72YjjtAVVXVMR6Pl6rVasfpTDFo0TsId1TVcEd9Fp
'@thumb+ b9RnpsTwDl5eVHysrKDpHPIyMj1+lMMWjJp4EAFg9Q52Hltp0e2xNARUVFVmVl5fPk8+joqJvOFIO2NoKwPGcMFd/apMc4A5SWlh4uLCzkMWEiF4CdxBkAZ/6RUChMYcL4AhQUFPCLi4sPMCHRjgASsw++lblhYW
'@thumb+ mNGQG4u7wGS6vrTBQWJwB89E6jn2VCoiiALp0X3q6Vw+vnpCC8YoHg+gb4/7wHnzXroOIHA/y+sMJ8M6SYAbDxXiwpKdnPhKwiALr0N+CdOgW899UQfPD1MJwQyuGS2Altag+cQKjMmp+h/PtIiJgAsPg+nHlRbm
'@thumb+ 7uU8wQq0SdVksDkJmT4qcuhooTv48+eUEBtVes0CSZhFMI9qYgEiImgPz8/P15eXls529Xos1scOt/mYeTtTjzbcXvQ4iG4d0vlXCxw44QrhAErsQZhJhf2QCHzbI7AC57Ms7+08zMzCeYoe1KtI8Z3a0qHxzHpP
'@thumb+ 8szvo+xE9hCNIjP1K/gctp2x0gOTn56aSkpOeYMEoOq/H6d1d98GrVALyFe/4gH0eTop9fNoOoywGvnZXApQEPTDiskQBkpj09PZ/IZDJBe3u7oKWl5bJUKj2HY1/09vaeZ61QKGpEItHHJoPOc3MeoNt0CyS2wK
'@thumb+ 4esAZAbL4Fs3+sg9azAO7AJjjsNj+WDQPU19fzsDHA7/cD3tnkugSv1wuzs7MRDgQC0N/fr6+tq/tmUCEdGhmWKTVDD7dKKR28OqRQmLSUREsNX2ttbb2GZcPb29TUdBAB1qxWK+Aswel0gt1uj/L4+Djp4EWKoi
'@thumb+ z4vZisVCoteHlZL9TUvEFqpaamHs7JyXmZLsyqsbGRPzY2tmowGACTPxCArAxZoZmZGU6em5uD7u7u0qKiog/xRn2BKRsWATCZTKv4mgUOh2PH4ns1O5nm5uYz5OliSkaKBXC5XFEJHsWkOFk1jUYDbW1tp5ly0f
'@thumb+ o3AEi/kO3EHgCPxwN9fX3xAyDbSPpJrVYD5qUB8E04PgCkScmS45lCbwExacS4AJD9VqlUgC+tdExWgjguAGSm+LoOcrmcjtmnKSaAhoaGQ+zpNz09vWdPTU3RxbaPkZicsHiUFzDloiUQCJ7B04rCVbiJ/3q8j9
'@thumb+ O4KjeMRqO7o6PjKFNuVz2JJpfE4/ZO1/p/QQkJfwNj/elyjoucxwAAAABJRU5ErkJggg==
