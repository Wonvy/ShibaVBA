'@id split-ppt-by-sections

'@name Split PPT by Sections
'@desc Intelligently splits the current presentation into 2 or 3 files based on PowerPoint section structure, preserving cover and instruction sections without modifying the original file.
'@author ShibaVBA
'@icon mso:FileSaveAs

Option Explicit

' =========================================================
' PPT 智能分卷工具
'
' 功能：
' 1. 自定义拆分成 2 份或 3 份
' 2. 封面和说明节完整复制到每个文件
' 3. 每个内容节尽量出现在每个文件
' 4. 优先按各文件剩余容量比例分配
' 5. 自动拆分大节
' 6. 严格检查每份内容页数
' 7. 复制原文件后删除多余页面，不修改原文件
' =========================================================


Public Sub SplitPPTBySections()

    On Error GoTo ErrorHandler

    If Application.Presentations.Count = 0 Then
        MsgBox "Please open a PPT file first!", vbExclamation, "Notice"
        Exit Sub
    End If

    ' =====================================================
    ' 一、用户配置
    ' =====================================================

    ' 每份文件需要的内容页数
    Dim TARGET_COUNTS As Variant
    TARGET_COUNTS = Array(100, 215)

    ' 需要完整保留的节名称
    Dim PROTECTED_SECTION_NAMES As Variant

    PROTECTED_SECTION_NAMES = Array( _
        "BUCK PPT", _
        "Instructions for Use" _
    )

    ' 输出文件名称前缀
    Dim FILE_PREFIX As String
    FILE_PREFIX = "_Part"

    ' =====================================================
    ' 二、初始化
    ' =====================================================

    Dim src As Presentation
    Set src = ActivePresentation

    If src.Path = "" Then
        MsgBox "Please save the original PPT file first!", vbExclamation
        Exit Sub
    End If

    Dim partCount As Long
    partCount = UBound(TARGET_COUNTS) + 1

    If partCount < 2 Or partCount > 3 Then
        MsgBox "Currently only splitting into 2 or 3 files is supported.", vbExclamation
        Exit Sub
    End If

    Dim target() As Long
    Dim remaining() As Long

    ReDim target(1 To partCount)
    ReDim remaining(1 To partCount)

    Dim p As Long
    Dim s As Long
    Dim i As Long

    Dim targetTotal As Long

    For p = 1 To partCount

        target(p) = CLng(TARGET_COUNTS(p - 1))

        If target(p) <= 0 Then
            MsgBox "Target slide count for each file must be greater than 0.", vbExclamation
            Exit Sub
        End If

        remaining(p) = target(p)
        targetTotal = targetTotal + target(p)

    Next p

    Dim slideTotal As Long
    Dim sectionTotal As Long

    slideTotal = src.Slides.Count
    sectionTotal = src.SectionProperties.Count

    If sectionTotal = 0 Then
        MsgBox "No PowerPoint sections detected.", vbExclamation
        Exit Sub
    End If

    ' =====================================================
    ' 三、建立节信息和分配矩阵
    ' =====================================================

    Dim secFirst() As Long
    Dim secCount() As Long
    Dim secProtected() As Boolean

    Dim alloc() As Long
    Dim keepSlide() As Boolean

    ReDim secFirst(1 To sectionTotal)
    ReDim secCount(1 To sectionTotal)
    ReDim secProtected(1 To sectionTotal)

    ReDim alloc(1 To sectionTotal, 1 To partCount)

    ReDim keepSlide(1 To slideTotal, 1 To partCount)

    Dim contentTotal As Long
    Dim protectedTotal As Long

    Dim sectionName As String
    Dim firstSlide As Long
    Dim sectionSlides As Long

    ' 先检查保护节名称是否存在
    For i = LBound(PROTECTED_SECTION_NAMES) _
             To UBound(PROTECTED_SECTION_NAMES)

        If Not SectionNameExists( _
            src, CStr(PROTECTED_SECTION_NAMES(i))) Then

            MsgBox "Protected section not found: " & vbCrLf & _
                   CStr(PROTECTED_SECTION_NAMES(i)) & vbCrLf & vbCrLf & _
                   "Please check whether the section names in the configuration match the PPT.", _
                   vbExclamation

            Exit Sub

        End If

    Next i

    ' 统计所有节
    For i = 1 To sectionTotal

        sectionName = src.SectionProperties.Name(i)

        firstSlide = src.SectionProperties.FirstSlide(i)
        sectionSlides = src.SectionProperties.SlidesCount(i)

        secFirst(i) = firstSlide
        secCount(i) = sectionSlides

        If sectionSlides > 0 Then

            If firstSlide < 1 Or _
               firstSlide + sectionSlides - 1 > slideTotal Then

                MsgBox "Invalid section position data: " & sectionName, vbCritical
                Exit Sub

            End If

            secProtected(i) = IsProtectedSection( _
                sectionName, PROTECTED_SECTION_NAMES)

            If secProtected(i) Then

                ' 保护节：所有文件完整保留
                protectedTotal = protectedTotal + sectionSlides

                For s = firstSlide To firstSlide + sectionSlides - 1

                    For p = 1 To partCount
                        keepSlide(s, p) = True
                    Next p

                Next s

            Else

                contentTotal = contentTotal + sectionSlides

            End If

        End If

    Next i

    ' 检查目标页数
    If contentTotal <> targetTotal Then

        MsgBox "Target slide count does not match actual content slide count!" & vbCrLf & vbCrLf & _
               "Actual content slides: " & contentTotal & vbCrLf & _
               "Total target slides: " & targetTotal & vbCrLf & vbCrLf & _
               "Note: Protected sections are not counted toward target slide counts.", _
               vbCritical

        Exit Sub

    End If

    ' =====================================================
    ' 四、第一轮：为每个大节预留基础页数
    '
    ' 大节页数 >= 文件数量时
    ' 每个文件先分配 1 张
    ' =====================================================

    For i = 1 To sectionTotal

        If secCount(i) > 0 And Not secProtected(i) Then

            If secCount(i) >= partCount Then

                For p = 1 To partCount

                    alloc(i, p) = 1
                    remaining(p) = remaining(p) - 1

                    If remaining(p) < 0 Then

                        MsgBox "The current target slide counts cannot guarantee that every major section " & _
                               "has at least one slide in every file." & vbCrLf & _
                               "Please increase the target slide count for the smaller file(s).", _
                               vbExclamation

                        Exit Sub

                    End If

                Next p

            End If

        End If

    Next i

    ' =====================================================
    ' 五、第二轮：处理小节
    '
    ' 小节页数不足文件数量时
    ' 优先分配到不同文件
    ' =====================================================

    For i = 1 To sectionTotal

        If secCount(i) > 0 And Not secProtected(i) Then

            If secCount(i) < partCount Then

                AllocateSmallSection _
                    secCount(i), i, remaining, alloc, partCount

            End If

        End If

    Next i

    ' =====================================================
    ' 六、第三轮：处理大节剩余页数
    '
    ' 根据各文件剩余容量比例分配
    ' 使用最大余数法保证总数精确
    ' =====================================================

    For i = 1 To sectionTotal

        If secCount(i) >= partCount And _
           Not secProtected(i) Then

            Dim extras As Long

            extras = secCount(i) - partCount

            AllocateProportionally _
                extras, i, remaining, alloc, partCount

        End If

    Next i

    ' =====================================================
    ' 七、最终容量检查
    ' =====================================================

    For p = 1 To partCount

        If remaining(p) <> 0 Then

            MsgBox "Final allocated slide count is incorrect!" & vbCrLf & _
                   "File: " & p & vbCrLf & _
                   "Unassigned remaining: " & remaining(p) & " slides", _
                   vbCritical

            Exit Sub

        End If

    Next p

    ' =====================================================
    ' 八、生成每个文件的幻灯片保留清单
    ' =====================================================

    Dim currentSlide As Long
    Dim assignedTotal As Long

    For i = 1 To sectionTotal

        If secCount(i) > 0 And Not secProtected(i) Then

            currentSlide = secFirst(i)
            assignedTotal = 0

            For p = 1 To partCount

                For s = 1 To alloc(i, p)

                    keepSlide(currentSlide, p) = True

                    currentSlide = currentSlide + 1
                    assignedTotal = assignedTotal + 1

                Next s

            Next p

            If assignedTotal <> secCount(i) Then

                MsgBox "Invalid section allocation count: " & _
                       src.SectionProperties.Name(i), vbCritical

                Exit Sub

            End If

        End If

    Next i

    ' =====================================================
    ' 九、显示拆分预览
    ' =====================================================

    Dim preview As String

    preview = "Split Plan Preview" & vbCrLf & vbCrLf

    For p = 1 To partCount

        preview = preview & _
            "File " & p & "：" & target(p) & " content slides" & vbCrLf

    Next p

    preview = preview & vbCrLf & _
              "Extra cover & instruction slides per file: " & _
              protectedTotal & " slides" & vbCrLf & vbCrLf & _
              "Start generating the files?"

    If MsgBox(preview, vbYesNo + vbQuestion, _
              "Smart PPT Split") <> vbYes Then

        Exit Sub

    End If

    ' =====================================================
    ' 十、创建输出目录
    ' =====================================================

    Dim folder As String

    folder = src.Path & "\Split_Output"

    If Dir(folder, vbDirectory) = "" Then
        MkDir folder
    End If

    Dim baseName As String
    Dim dotPosition As Long

    dotPosition = InStrRev(src.Name, ".")

    If dotPosition > 0 Then
        baseName = Left(src.Name, dotPosition - 1)
    Else
        baseName = src.Name
    End If

    Dim outPath() As String
    ReDim outPath(1 To partCount)

    For p = 1 To partCount

        outPath(p) = folder & "\" & baseName & _
                     FILE_PREFIX & Format(p, "00") & ".pptx"

    Next p

    ' 询问是否覆盖已有文件
    Dim hasExisting As Boolean

    For p = 1 To partCount

        If Dir(outPath(p)) <> "" Then
            hasExisting = True
        End If

    Next p

    If hasExisting Then

        If MsgBox("Files with the same name exist in the output directory. Overwrite?", _
                  vbYesNo + vbQuestion) <> vbYes Then

            Exit Sub

        End If

        For p = 1 To partCount

            If Dir(outPath(p)) <> "" Then
                Kill outPath(p)
            End If

        Next p

    End If

    ' =====================================================
    ' 十一、复制原始 PPT 并删除多余幻灯片
    ' =====================================================

    Dim outPres As Presentation
    Dim expectedSlides As Long

    For p = 1 To partCount

        ' 复制原始 PPT
        src.SaveCopyAs outPath(p), _
                       ppSaveAsOpenXMLPresentation

        ' 打开副本
        Set outPres = Presentations.Open( _
            FileName:=outPath(p), _
            ReadOnly:=msoFalse, _
            Untitled:=msoFalse, _
            WithWindow:=msoFalse)

        ' 从后往前删除，避免幻灯片索引变化
        For s = slideTotal To 1 Step -1

            If Not keepSlide(s, p) Then
                outPres.Slides(s).Delete
            End If

        Next s

        ' 检查最终页数
        expectedSlides = target(p) + protectedTotal

        If outPres.Slides.Count <> expectedSlides Then

            Err.Raise vbObjectError + 200, , _
                "File " & p & " has an incorrect final slide count. " & _
                "Expected: " & expectedSlides & _
                ", Actual: " & outPres.Slides.Count

        End If

        outPres.Save
        outPres.Close

        Set outPres = Nothing

    Next p

    ' =====================================================
    ' 十二、完成
    ' =====================================================

    Dim result As String

    result = "PPT split successfully!" & vbCrLf & vbCrLf

    For p = 1 To partCount

        result = result & _
            "File " & p & "：" & target(p) & _
            " content slides + " & protectedTotal & _
            " cover & instruction slides" & vbCrLf

    Next p

    result = result & vbCrLf & _
             "Saved to: " & folder

    MsgBox result, vbInformation

    Exit Sub


' =========================================================
' 错误处理
' =========================================================

ErrorHandler:

    Dim errorMessage As String
    errorMessage = Err.Description

    On Error Resume Next

    If Not outPres Is Nothing Then
        outPres.Close
    End If

    MsgBox "An error occurred while splitting: " & vbCrLf & vbCrLf & _
           errorMessage, vbCritical

End Sub


' =========================================================
' 判断是否为保护节
' =========================================================

Private Function IsProtectedSection( _
    ByVal sectionName As String, _
    ByVal protectedNames As Variant) As Boolean

    Dim i As Long

    For i = LBound(protectedNames) To UBound(protectedNames)

        If StrComp(sectionName, _
                   CStr(protectedNames(i)), _
                   vbTextCompare) = 0 Then

            IsProtectedSection = True
            Exit Function

        End If

    Next i

    IsProtectedSection = False

End Function


' =========================================================
' 检查保护节是否存在
' =========================================================

Private Function SectionNameExists( _
    ByVal pres As Presentation, _
    ByVal sectionName As String) As Boolean

    Dim i As Long

    For i = 1 To pres.SectionProperties.Count

        If StrComp( _
            pres.SectionProperties.Name(i), _
            sectionName, vbTextCompare) = 0 Then

            SectionNameExists = True
            Exit Function

        End If

    Next i

    SectionNameExists = False

End Function


' =========================================================
' 小节分配
'
' 先尽量分配到不同文件
' 如果容量不足，再分配到已有容量的文件
' =========================================================

Private Sub AllocateSmallSection( _
    ByVal sectionSlides As Long, _
    ByVal sectionIndex As Long, _
    ByRef remaining() As Long, _
    ByRef alloc() As Long, _
    ByVal partCount As Long)

    Dim selected() As Boolean

    ReDim selected(1 To partCount)

    Dim j As Long
    Dim p As Long
    Dim bestIndex As Long

    ' 第一轮：优先分配到不同文件
    For j = 1 To sectionSlides

        bestIndex = 0

        For p = 1 To partCount

            If Not selected(p) And remaining(p) > 0 Then

                If bestIndex = 0 Then

                    bestIndex = p

                ElseIf remaining(p) > remaining(bestIndex) Then

                    bestIndex = p

                End If

            End If

        Next p

        ' 如果没有新的文件可选，允许同一文件继续分配
        If bestIndex = 0 Then

            For p = 1 To partCount

                If remaining(p) > 0 Then

                    If bestIndex = 0 Then

                        bestIndex = p

                    ElseIf remaining(p) > remaining(bestIndex) Then

                        bestIndex = p

                    End If

                End If

            Next p

        End If

        If bestIndex = 0 Then

            Err.Raise vbObjectError + 301, , _
                      "Insufficient capacity for minor section allocation."

        End If

        alloc(sectionIndex, bestIndex) = _
            alloc(sectionIndex, bestIndex) + 1

        remaining(bestIndex) = remaining(bestIndex) - 1

        selected(bestIndex) = True

    Next j

End Sub


' =========================================================
' 大节按剩余容量比例分配
'
' 使用最大余数法
' 确保分配数量精确
' =========================================================

Private Sub AllocateProportionally( _
    ByVal extras As Long, _
    ByVal sectionIndex As Long, _
    ByRef remaining() As Long, _
    ByRef alloc() As Long, _
    ByVal partCount As Long)

    If extras = 0 Then Exit Sub

    Dim totalCapacity As Long
    Dim p As Long

    Dim raw As Double
    Dim whole As Long

    Dim fractions() As Double
    Dim selected() As Boolean

    ReDim fractions(1 To partCount)
    ReDim selected(1 To partCount)

    For p = 1 To partCount
        totalCapacity = totalCapacity + remaining(p)
    Next p

    If extras > totalCapacity Then

        Err.Raise vbObjectError + 302, , _
                  "Insufficient capacity for major section allocation. Please check global allocation."

    End If

    Dim used As Long

    ' 第一轮：按比例取整数部分
    For p = 1 To partCount

        raw = CDbl(extras) * remaining(p) / totalCapacity

        whole = Fix(raw)

        alloc(sectionIndex, p) = _
            alloc(sectionIndex, p) + whole

        remaining(p) = remaining(p) - whole

        fractions(p) = raw - whole

        used = used + whole

    Next p

    ' 第二轮：最大余数法补齐
    Dim bestIndex As Long
    Dim bestFraction As Double

    Do While used < extras

        bestIndex = 0
        bestFraction = -1

        For p = 1 To partCount

            If remaining(p) > 0 And Not selected(p) Then

                If fractions(p) > bestFraction Then

                    bestFraction = fractions(p)
                    bestIndex = p

                End If

            End If

        Next p

        If bestIndex = 0 Then

            Err.Raise vbObjectError + 303, , _
                      "Largest-remainder allocation failed."

        End If

        alloc(sectionIndex, bestIndex) = _
            alloc(sectionIndex, bestIndex) + 1

        remaining(bestIndex) = remaining(bestIndex) - 1

        selected(bestIndex) = True

        used = used + 1

    Loop

End Sub
