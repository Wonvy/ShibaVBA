'@id incremental-save
'@name Incremental Save
'@desc Automatically saves incremental versions. [Click] Increments version numbers (e.g., v1 becomes v2, v1.1 becomes v1.2) and moves the previous version to a history folder.
'@author Xiaowan Briefing
'@icon mso:FileSaveAs

Option Explicit
Option Base 0

Sub bt_IncrementalSave()
    On Error GoTo hexit
    Dim presentation As Object
    If Application.Presentations.Count = 0 Then
        MsgBox "No presentation is currently open.", vbExclamation
        Exit Sub
    End If
    Set presentation = ActivePresentation

    If presentation.Path = "" Then
        MsgBox "Please save the current presentation before running Incremental Save.", vbExclamation
        Exit Sub
    End If

    Dim originalPath As String
    originalPath = presentation.FullName
    Dim originalFileName As String
    originalFileName = Mid(originalPath, InStrRev(originalPath, "\") + 1)
    Dim extension As String
    extension = Mid(originalPath, InStrRev(originalPath, "."))
    Dim directory As String
    directory = left(originalPath, InStrRev(originalPath, "\") - 1)

    ' 生成新的文件名
    Dim newFileName As String
    newFileName = GenerateIncrementedFileName(originalFileName)
    Debug.Print "newFileName: " & newFileName
    Dim newFilePath As String
    newFilePath = directory & "\" & newFileName
    ' 检查文件是否已存在
    Dim newBaseName As String
    newBaseName = left(newFileName, Len(newFileName) - Len(extension))
    Dim counter As Integer
    counter = 1
    Dim finalPath As String
    finalPath = newFilePath
    Do While Dir(finalPath) <> ""
        finalPath = directory & "\" & newBaseName & "_" & counter & extension
        counter = counter + 1
    Loop

    ' 保存前，记录旧文件路径
    Dim oldFilePath As String
    oldFilePath = originalPath
 
    ' 直接另存为新文件，当前文档会变成新文件
    presentation.SaveAs finalPath

    ' 保存成功后，将旧文件移动到“版本历史”文件夹
    Dim historyDir As String
    historyDir = directory & "\Version History"
    If Dir(historyDir, vbDirectory) = "" Then
        MkDir historyDir
    End If
    Dim oldFileName As String
    oldFileName = Mid(oldFilePath, InStrRev(oldFilePath, "\") + 1)
    Dim historyFilePath As String
    historyFilePath = historyDir & "\" & oldFileName
    
    ' 避免覆盖历史文件
    Dim historyCounter As Integer
    historyCounter = 1
    Dim historyFinalPath As String
    historyFinalPath = historyFilePath
    Do While Dir(historyFinalPath) <> ""
        historyFinalPath = historyDir & "\" & left(oldFileName, Len(oldFileName) - Len(extension)) & "_" & historyCounter & extension
        historyCounter = historyCounter + 1
    Loop

    ' 只有当旧文件和新文件路径不同才移动
    If oldFilePath <> finalPath And Dir(oldFilePath) <> "" Then
        Name oldFilePath As historyFinalPath
    End If



    'MsgBox "文件已保存为：" & Mid(finalPath, InStrRev(finalPath, "\") + 1) & "，旧文件已归档到‘版本历史’文件夹。", vbInformation
    Exit Sub
hexit: WriteLog "bt_IncrementalSave", Err.Number, Err.Description
End Sub

Function GenerateIncrementedFileName(originalFileName As String) As String
    On Error GoTo hexit
    ' 获取文件后缀（例如：.pptx）
    Dim extension As String
    extension = Mid(originalFileName, InStrRev(originalFileName, "."))
    
    ' 移除文件后缀
    Dim fileNameWithoutExtension As String
    fileNameWithoutExtension = left(originalFileName, Len(originalFileName) - Len(extension))
    Debug.Print "fileNameWithoutExtension：" & fileNameWithoutExtension

    ' 匹配版本号的正则表达式模式
    ' 支持 v0, v1, v1.0, v1.9, v2.0 等格式
    Dim regex As Object
    Set regex = CreateObject("VBScript.RegExp")
    regex.IgnoreCase = True
    regex.Global = True
    regex.Pattern = "(.*?)(v(\d+)(?:\.(\d+))?)(.*)"
    
    Dim matches As Object
    Set matches = regex.Execute(fileNameWithoutExtension)
    
    If matches.count > 0 Then
        Dim prefix As String
        prefix = matches(0).SubMatches(0)
        Dim versionPrefix As String
        versionPrefix = matches(0).SubMatches(1)
        Dim majorVersion As Integer
        majorVersion = CInt(matches(0).SubMatches(2))
        Dim minorVersion As String
        minorVersion = matches(0).SubMatches(3)
        Dim suffix As String
        suffix = matches(0).SubMatches(4)

        Dim newVersion As String
        If minorVersion <> "" Then
            Dim minor As Integer
            minor = CInt(minorVersion)
            If minor = 9 Then
                ' v1.9 -> v2.0
                newVersion = "v" & majorVersion + 1 & ".0"
            Else
                ' v1.0 -> v1.1, v1.1 -> v1.2 等
                newVersion = "v" & majorVersion & "." & minor + 1
            End If
        Else
            ' 没有小数点的情况：v0 -> v1, v1 -> v2
            newVersion = "v" & majorVersion + 1
        End If

        ' 拼接新的文件名（添加后缀）
        GenerateIncrementedFileName = prefix & newVersion & suffix & extension
    Else
        ' 没有找到版本号，添加 v1 并返回文件名
        GenerateIncrementedFileName = fileNameWithoutExtension & " v1" & extension
    End If
    Exit Function
hexit: WriteLog "GenerateIncrementedFileName", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAATWSURBVFhH7ZV7TFNXHMebuW
'@thumb+ WD/WP2l9u/Sxaz8Q/ZH0tMGDh5TQpM14DAoAOEVqDA2KZQoEClRJTHeENboCBPAS1d6W3vLa/yhsnkHTWIhUScOJyr25DXb+fc3SoUNh0juj/4Jd80pznnfD7nd9p7Wf+LivXMeyvZS+4r9pZzk7ylXKF7ETfKPn
'@thumb+ tXI/QsovcW+5UFJnGkhxn0X5XkJfWviRmCysgekId2AJU/AfOTJrgzvjuZnzABkT0Gcl4H1Mb8ADlBV+Y/eufzNxg8EjhRElgR1Q0lfApy/NVgqJ6A3S596SjkBKihLMIAOcHNc2xbthWDRwKoNYrILiRA0gLtFW
'@thumb+ PMst0rXck1RqATCxj3BPYE9gRemkCFoBvygprvvhSBQq4Oyr7qWMzkKy8nsVj7GPyLEWiXTYL0pHZBkKan3NL0Xc5hle8y+BcjMNp48ybvtLrKJY1aOp7RC+yzuilHYcOHWwW+UENn1TizbHdqfX399vnaofwPTk
'@thumb+ n92WJy+viFHvDKuQqu8UrJFoG8QA00pfXB4h0TPHrwB5gWd57lh2uwbFq+Ja67Wn04kXjsLtYNOkTLfdmS1hufJqrKD3JEr20RKObroDBEC9JwEkqj9CCP3EkoqIw2QN1pw1yEpLXpiIh46CnRAyezD1ySW4ZcQr
'@thumb+ KOBtiJXqfhuCwFzBKFIQTz+fwpQGvkvDZQhLfOhiZpmxzFWhrucZYEVwm56iumenP5l9Wi/WFvMvjtBcwpCtVCfjBBp+AZyQ/WQCm/HS5GtxvDUqlG51TdBji14pVCaMoj26byg1T3//Y5sAnO04EsgoKquE6ojj
'@thumb+ dAbVIX1CQY4CIab5emlEFoTOiZ5qeQlyzh3slaolRAXauN6v/nJ+FGgVxuC4zqb8PK41VYerQMP6Mf5m+/LNFjy9C/9tX1CWF5X7lj8sa245NrtXKBfkQR3vHsR7GlgHHsHr15X9N1yA8iQJU1RI8tC/3VxhNrBm
'@thumb+ WfJLT86ilpBY9UBE8lGTg1huF4z38tcOvHuzRAUzAMGV5KUHzT/uTE5kLwMaGiT+YgRPA0Bi4hUdsJnTyCGjfD/5MAfpZn+ajou94ogOCjsYr+ksNCzVN4KrmK7py0hOPsqgCCj5wp6ytGJzdhuGcqBc4pulVOgq
'@thumb+ YFtX3SEo6zrYDohPRkZVTPcwlUxnbQ47X19Rtm+GcM3ElErIXIuutGtTOd5ae2wnG2FUjkFB9VCAwgD2vbNBkLzIz8RAPNAk3iQVhbWZn8rnk4wCHu+9+Pneug247hfheoejS1/d6UiX73b9zLnG0FcGVwL52pQN
'@thumb+ eArwJPwikO1sPcyANaoFNxHQoCSFBLhkHTO1PxfkSdyD1Fk44F3CRtwCvqUqErGcBzp/sXoCiIerLPxlRFDyAB1YKTjZM1g35a6QH1ccU8nTE3uHkWW2ZzlcbKRL2RkA0ZS78ljblfqmYVAo3e/7y+7ljmALiLyT
'@thumb+ zXFE2eZ6yypeFcp7JVMTxPyAZnFXGUMTtQacR7WKaQr53L5DYQtra2rzLYzWWDzJxs/Kxxi9jsENSmA7hVVgdYtlZ+Tn7Wh4LS33NLJkz4deouJu47xtV/3GZnt8+H5bMfzcOnotfgtfQeFrE/yMHvgFdQdlb2Me
'@thumb+ UcD0nrtGv8la8Phee9zXy9w2Kx/gQwUYyEgQQJLQAAAABJRU5ErkJggg==
