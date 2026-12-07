'@id variable-text
'@name Variable Text
'@desc Select multiple shapes or slides. [Click] Update text variables. [Ctrl+Click] Clear variable metadata on selected slides. [Shift+Click] Select variable text shapes on the current slide.
'@author Xiaowan Briefing
'@icon mso:TextDialog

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

Public Sub GenerateTextFromLayerVariables()
    Dim oSlide As slide
    Dim oShape As shape
    Dim originalName As String
    Dim generatedText As String
    Dim sldRange As SlideRange
    Dim firstPicked As Boolean
    Dim tSlide As slide
    Dim shp As shape

    If ActiveWindow Is Nothing Or ActiveWindow.Selection Is Nothing Then
        MsgBox "Please select the slides to process first.", vbInformation
        Exit Sub
    End If

    On Error Resume Next
    Set sldRange = ActiveWindow.Selection.SlideRange
    On Error GoTo 0
    If sldRange Is Nothing Then
        MsgBox "Please select the slides to process.", vbInformation
        Exit Sub
    End If

    ' -------- Ctrl 模式：将所选页中，带有变量的图层，名称还原成“文本框” --------
    If isCtrlPressed Then
        For Each oSlide In sldRange
            For Each oShape In oSlide.Shapes
                If HasVariablePlaceholder(oShape.name) Then
                    On Error Resume Next
                    oShape.name = "Text Box"
                    On Error GoTo 0
                End If
            Next oShape
        Next oSlide
        Exit Sub
    End If

    ' -------- Shift 模式：当前页面，选择所有名称包含合法占位符的形状（多选）--------
    If isShiftPressed Then
        Set tSlide = sldRange(1)
        firstPicked = False

        For Each shp In tSlide.Shapes
            If HasVariablePlaceholder(shp.name) Then
                If Not firstPicked Then
                    shp.Select Replace:=True
                    firstPicked = True
                Else
                    shp.Select Replace:=False
                End If
            End If
        Next shp

        If Not firstPicked Then
            MsgBox "No shapes with valid '%...%' placeholders found on the current slide.", vbInformation
        End If
        Exit Sub
    End If

    ' -------- 正常模式：解析变量并写入文本 --------
    For Each oSlide In sldRange
        For Each oShape In oSlide.Shapes
            originalName = oShape.name
            If HasVariablePlaceholder(originalName) Then
                generatedText = ResolveVariables(originalName, oSlide)
                If oShape.HasTextFrame Then
                    oShape.TextFrame.TextRange.Text = generatedText
                End If
            End If
        Next oShape
    Next oSlide
End Sub

Private Function HasVariablePlaceholder(ByVal nm As String) As Boolean
    Static re As Object
    If re Is Nothing Then
        Set re = CreateObject("VBScript.RegExp")
        re.Global = True
        re.IgnoreCase = True
        re.Pattern = "%[^%]+%"   ' 至少一个字符，且以%起止；允许名称里出现多个占位符
    End If
    HasVariablePlaceholder = re.Test(nm)
End Function

Private Function ResolveVariables(inputText As String, ByVal oSlide As slide) As String
    Dim regex As Object, matches As Object, match As Object
    Dim result As String
    Dim varContent As String, varValue As String
    Dim colonPos As Integer
    Dim formatLen As Integer
    Dim formatStyle As String
    Dim s As String, isFloat As Boolean

    result = inputText
    Set regex = CreateObject("VBScript.RegExp")
    regex.Global = True
    regex.Pattern = "%([^%]+)%"

    Set matches = regex.Execute(result)

    For Each match In matches
        varContent = match.SubMatches(0)
        formatLen = 0
        formatStyle = ""

        ' 分离 :参数
        If InStr(varContent, "]") > 0 Then
            colonPos = InStr(InStr(varContent, "]") + 1, varContent, ":")
        Else
            colonPos = InStr(varContent, ":")
        End If

        If colonPos > 0 Then
            Dim param As String
            param = Mid$(varContent, colonPos + 1)

            If IsNumeric(param) Then
                formatLen = CInt(param)
            Else
                formatStyle = UCase$(param)
            End If

            varContent = left$(varContent, colonPos - 1)
        End If

        ' 计算变量/表达式
        varValue = EvaluateVariable(varContent, oSlide)

        ' 应用补零
        If formatLen > 0 And IsNumericForFormat(varValue) Then
            s = CStr(varValue)
            isFloat = (InStr(s, ".") > 0)
            If isFloat Then
                varValue = FormatDecimalNoRound(s, formatLen)
            Else
                varValue = right$(String$(formatLen, "0") & s, formatLen)
            End If
        End If

        ' 应用样式
        If Len(formatStyle) > 0 Then
            varValue = ConvertNumberStyle(varValue, formatStyle)
        End If

        result = Replace$(result, match.Value, varValue)
    Next match

    result = Replace$(result, "%%", "%")
    ResolveVariables = result
End Function

Private Function EvaluateVariable(ByVal varContent As String, ByVal oSlide As slide) As String
    Dim resultNum As Double, regex As Object, tempExpr As String

    If InStr(varContent, "[") = 1 And right$(varContent, 1) = "]" Then
        tempExpr = Mid$(varContent, 2, Len(varContent) - 2)
        Set regex = CreateObject("VBScript.RegExp")
        With regex
            .Global = True
            .IgnoreCase = True
            .Pattern = "\b(SLIDENUMBER|SECTIONNAME|SECTIONINDEX|TIME|YEAR|DATE|WEEKDAY|TOTALSLIDES)\b"
        End With
        tempExpr = ReplaceVariablesInExpression(tempExpr, oSlide, regex)
        On Error Resume Next
        resultNum = EvaluateSimpleExpression(tempExpr)
        If Err.Number <> 0 Then
            EvaluateVariable = "#Expression Error: " & tempExpr & " (" & Err.Description & ")#"
            Err.Clear: Exit Function
        End If
        On Error GoTo 0
        EvaluateVariable = CStr(resultNum)
    Else
        EvaluateVariable = GetVariableValue(varContent, oSlide)
    End If
End Function

Private Function IsNumericForFormat(ByVal s As String) As Boolean
    Dim t As String: t = Trim$(s)
    IsNumericForFormat = (Len(t) > 0 And IsNumeric(t))
End Function

Private Function FormatDecimalNoRound(ByVal s As String, ByVal places As Integer) As String
    Dim neg As Boolean, p As Long, intPart As String, fracPart As String
    If places < 0 Then places = 0
    s = Trim$(s)
    neg = (left$(s, 1) = "-"): If neg Then s = Mid$(s, 2)
    p = InStr(s, ".")
    If p = 0 Then
        intPart = s: fracPart = ""
    Else
        intPart = left$(s, p - 1): fracPart = Mid$(s, p + 1)
    End If
    If Len(fracPart) >= places Then
        fracPart = left$(fracPart, places)
    Else
        fracPart = fracPart & String$(places - Len(fracPart), "0")
    End If
    If places > 0 Then s = intPart & "." & fracPart Else s = intPart
    If neg Then s = "-" & s
    FormatDecimalNoRound = s
End Function

Private Function ConvertNumberStyle(ByVal s As String, ByVal style As String) As String
    Select Case style
        Case "CN"
            ConvertNumberStyle = ArabicToChinese(s, False)
        Case "CNU"
            ConvertNumberStyle = ArabicToChinese(s, True)
        Case "ROMA"
            ConvertNumberStyle = ArabicToRoman(Fix(val(s)))  ' 截断整数部分
        Case "CIRC"
            ConvertNumberStyle = ArabicToCircled(s)          ' 改为字符串输入，支持整数+小数
        Case Else
            ConvertNumberStyle = s
    End Select
End Function

Private Function ReplaceVariablesInExpression(ByVal expr As String, ByVal oSlide As slide, ByVal regex As Object) As String
    Dim matches As Object, m As Object, result As String, val As String
    result = expr
    Set matches = regex.Execute(result)
    For Each m In matches
        val = GetVariableValue(m.Value, oSlide)
        result = Replace$(result, m.Value, val)
    Next m
    ReplaceVariablesInExpression = result
End Function

Private Function EvaluateSimpleExpression(ByVal expr As String) As Double
    Dim tokens As Collection, rpn As Collection, result As Double
    expr = Trim$(expr)
    expr = Replace$(expr, " ", "")
    Set tokens = Tokenize(expr)
    Set rpn = ShuntingYard(tokens)
    result = EvalRPN(rpn)
    EvaluateSimpleExpression = result
End Function

Private Function GetVariableValue(ByVal varName As String, ByVal oSlide As slide) As String
    Select Case UCase$(Trim$(varName))
        Case "SLIDENUMBER": GetVariableValue = CStr(oSlide.SlideNumber)
        Case "SECTIONNAME"
            If oSlide.sectionIndex > 0 Then
                GetVariableValue = oSlide.Parent.SectionProperties.name(oSlide.sectionIndex)
            Else
                GetVariableValue = "No Section"
            End If
        Case "SECTIONINDEX": GetVariableValue = CStr(oSlide.sectionIndex)
        Case "TIME": GetVariableValue = Format(Now, "HH:nn")
        Case "YEAR": GetVariableValue = Format(Now, "yyyy")
        Case "DATE": GetVariableValue = Format(Now, "yyyy-mm-dd")
        Case "WEEKDAY": GetVariableValue = WeekdayName(Weekday(Now), True)
        Case "TOTALSLIDES": GetVariableValue = CStr(oSlide.Parent.Slides.count)
        Case Else: GetVariableValue = "#Unknown Variable:" & varName & "#"
    End Select
End Function

Private Function ArabicToChinese(ByVal s As String, ByVal isUpper As Boolean) As String
    Dim digitsLower, digitsUpper, digits
    digitsLower = Array("zero", "one", "two", "three", "four", "five", "six", "seven", "eight", "nine")
    digitsUpper = Array("zero", "ONE", "TWO", "THREE", "FOUR", "FIVE", "SIX", "SEVEN", "EIGHT", "NINE")

    If isUpper Then
        digits = digitsUpper
    Else
        digits = digitsLower
    End If

    Dim i As Integer, ch As String, result As String
    result = ""

    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        Select Case ch
            Case "0" To "9"
                result = result & digits(CInt(ch))
            Case "."
                result = result & "point"
            Case "-"
                result = result & "minus"
        End Select
    Next i

    ArabicToChinese = result
End Function

Private Function ArabicToRoman(ByVal n As Long) As String
    Dim nums, romans, res As String, i As Integer
    nums = Array(1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1)
    romans = Array("M", "CM", "D", "CD", "C", "XC", "L", "XL", "X", "IX", "V", "IV", "I")

    res = ""
    For i = 0 To UBound(nums)
        Do While n >= nums(i)
            res = res & romans(i)
            n = n - nums(i)
        Loop
    Next i
    ArabicToRoman = res
End Function

Private Function ArabicToCircled(ByVal s As String) As String
    Dim intPart As String, fracPart As String
    Dim n As Long, result As String
    Dim i As Long, ch As String
    Dim isNeg As Boolean
    
    ' 负号处理
    isNeg = (left$(s, 1) = "-")
    If isNeg Then s = Mid$(s, 2)
    
    ' 拆分整数和小数部分
    If InStr(s, ".") > 0 Then
        intPart = left$(s, InStr(s, ".") - 1)
        fracPart = Mid$(s, InStr(s, ".") + 1)
    Else
        intPart = s
        fracPart = ""
    End If
    
    ' 整数部分
    If IsNumeric(intPart) And Len(intPart) > 0 Then
        n = CLng(intPart)
        If n >= 1 And n <= 50 Then
            intPart = CircledSingleNumber(n)
        Else
            intPart = CircledDigits(intPart)
        End If
    End If
    
    ' 小数部分（逐位转换）
    If Len(fracPart) > 0 Then
        fracPart = CircledDigits(fracPart)
    End If
    
    ' 拼接结果
    result = IIf(isNeg, "-", "") & intPart
    If Len(fracPart) > 0 Then
        result = result & "." & fracPart
    End If
    ArabicToCircled = result
End Function

Private Function Tokenize(ByVal s As String) As Collection
    Dim i As Long, ch As String, buf As String
    Dim tokens As New Collection
    i = 1
    Do While i <= Len(s)
        ch = Mid$(s, i, 1)
        If ch = " " Or ch = vbTab Then
            i = i + 1: GoTo ContinueLoop
        End If
        ' 一元 +/- 检测
        If ch = "+" Or ch = "-" Then
            If tokens.count = 0 Or IsOpOrLeftParen(tokens(tokens.count)) Then
                buf = ch: i = i + 1
                Do While i <= Len(s)
                    ch = Mid$(s, i, 1)
                    If (ch Like "[0-9]") Or ch = "." Or ch = "E" Or ch = "e" Or ch = "+" Or ch = "-" Then
                        If (ch = "+" Or ch = "-") Then
                            If UCase$(right$(buf, 1)) <> "E" Then Exit Do
                        End If
                        buf = buf & ch: i = i + 1
                    Else: Exit Do
                    End If
                Loop
                tokens.add buf: GoTo ContinueLoop
            End If
        End If
        ' 数字
        If (ch Like "[0-9]") Or ch = "." Then
            buf = ""
            Do While i <= Len(s)
                ch = Mid$(s, i, 1)
                If (ch Like "[0-9]") Or ch = "." Or ch = "E" Or ch = "e" Or ch = "+" Or ch = "-" Then
                    If (ch = "+" Or ch = "-") Then
                        If UCase$(right$(buf, 1)) <> "E" Then Exit Do
                    End If
                    buf = buf & ch: i = i + 1
                Else: Exit Do
                End If
            Loop
            tokens.add buf: GoTo ContinueLoop
        End If
        ' 括号/运算符
        Select Case ch
            Case "(", ")", "+", "-", "*", "/", "\": tokens.add ch: i = i + 1
            Case Else: Err.Raise 1004, , "Invalid character: " & ch
        End Select
ContinueLoop:
    Loop
    Set Tokenize = tokens
End Function

Private Function ShuntingYard(ByVal tokens As Collection) As Collection
    Dim output As New Collection, opStack As New Collection
    Dim t As Variant, tok As String
    Dim prec As Object: Set prec = CreateObject("Scripting.Dictionary")
    prec.add "+", 1: prec.add "-", 1
    prec.add "*", 2: prec.add "/", 2: prec.add "\", 2
    For Each t In tokens
        tok = CStr(t)
        If IsNumeric(tok) Then
            output.add tok
        ElseIf tok = "(" Then
            opStack.add tok
        ElseIf tok = ")" Then
            Do While opStack.count > 0 And opStack(opStack.count) <> "("
                output.add opStack(opStack.count)
                opStack.Remove opStack.count
            Loop
            If opStack.count = 0 Then Err.Raise 1005, , "Mismatched parentheses"
            opStack.Remove opStack.count
        ElseIf prec.exists(tok) Then
            Do While opStack.count > 0
                Dim top As String: top = opStack(opStack.count)
                If prec.exists(top) Then
                    If prec(top) >= prec(tok) Then
                        output.add top
                        opStack.Remove opStack.count
                    Else: Exit Do
                    End If
                Else: Exit Do
                End If
            Loop
            opStack.add tok
        Else
            Err.Raise 1006, , "Unknown token: " & tok
        End If
    Next t
    Do While opStack.count > 0
        If opStack(opStack.count) = "(" Or opStack(opStack.count) = ")" Then Err.Raise 1005, , "Mismatched parentheses"
        output.add opStack(opStack.count)
        opStack.Remove opStack.count
    Loop
    Set ShuntingYard = output
End Function

Private Function EvalRPN(ByVal rpn As Collection) As Double
    Dim st() As Double, top As Long: top = 0
    Dim t As Variant, tok As String, a As Double, b As Double, v As Double
    For Each t In rpn
        tok = CStr(t)
        If IsNumeric(tok) Then
            top = top + 1: ReDim Preserve st(1 To top)
            st(top) = CDbl(tok)
        Else
            If top < 2 Then Err.Raise 1007, , "Expression error: insufficient operands"
            b = st(top): top = top - 1
            a = st(top): top = top - 1
            Select Case tok
                Case "+": v = a + b
                Case "-": v = a - b
                Case "*": v = a * b
                Case "/": v = a / b
                Case "\": If b = 0 Then Err.Raise 11, , "Division by zero": v = a \ b
                Case Else: Err.Raise 1006, , "Unknown operator: " & tok
            End Select
            top = top + 1: ReDim Preserve st(1 To top)
            st(top) = v
        End If
    Next t
    If top <> 1 Then Err.Raise 1008, , "Expression error: stack not empty"
    EvalRPN = st(1)
End Function

Private Function CircledSingleNumber(ByVal n As Long) As String
    Select Case n
        Case 1 To 20: CircledSingleNumber = ChrW(&H245F + n)  ' ①–?
        Case 21 To 35: CircledSingleNumber = ChrW(&H3250 + n) ' ?–?
        Case 36 To 50: CircledSingleNumber = ChrW(&H32B0 + n) ' ?–?
        Case Else: CircledSingleNumber = CStr(n)
    End Select
End Function

Private Function CircledDigits(ByVal s As String) As String
    Dim i As Long, ch As String, result As String
    result = ""
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        Select Case ch
            Case "0": result = result & "?"
            Case "1": result = result & "①"
            Case "2": result = result & "②"
            Case "3": result = result & "③"
            Case "4": result = result & "④"
            Case "5": result = result & "⑤"
            Case "6": result = result & "⑥"
            Case "7": result = result & "⑦"
            Case "8": result = result & "⑧"
            Case "9": result = result & "⑨"
            Case Else: result = result & ch
        End Select
    Next i
    CircledDigits = result
End Function

Private Function IsOpOrLeftParen(ByVal tok As String) As Boolean
    IsOpOrLeftParen = (tok = "(" Or tok = "+" Or tok = "-" Or tok = "*" Or tok = "/" Or tok = "\")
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAALESURBVFhH7VZJa1NhFI0FrY
'@thumb+ YiqZvQEG0oGkUiIYuQgWSRAUMGyDzPc36BiFaEbgQRXSiKP0FcuRFdKEVUBLUWXFgURESoonShoRYjPM99vQHBtGLzXkHIgct7ufcbzj33ft+LYoQR/meMw/awjZFj2+ByuZzRaPReIpFYJAuFQqfgJkLbg0gkcr
'@thumb+ 7ZbAqtVkvodDpCLpdbMplMMxyWF3a7fapYLD6s1WpCqVQSqtUqPXupVCrHQ+SFx+NJYcNv5XJ5Dc8l2BqRQSluILxrfZR82JlOp6+Q/Nh4GUrMwRYbjYaQz+ffud3uYzxOHqD5jhYKhVdEAHV/FovFDoDIZSJQqV
'@thumb+ R+JJPJEzxUHiDLKjYS6w7JL5APJLIgsUokoMYdm802IQ6WAROQ/yZv1AUBLznRlDP4/ZRUwXPZ5/MdF0dLDZx1Ezb4SAQg/wO9Xj/FIUU2m71KjUiG2Dl2SwtkfJLkr9fr1HCzcO1Yj4jkYijDCqmAHnlkNBqnOS
'@thumb+ QNdDrdXsg/zzJ/CofDDg6JMBgMqkwm85jL8z0YDCY4JA0CgYAP5/4z3XzY4LZKpdoP9+7fDVfzpb5CVBL4pLuaUVdxcb71vuC4vUD3L8D6zwVI/x4kxT7A+xv4DvP04WCxWKaR9RPKjEiQzO12+w8jPxGkMSDyEy
'@thumb+ QbvMRwwIcnj6y7RADPt/F4fA5H7bTf75/tG/1Gmc4g8/tEglRAT9zSarVDl2Eci16n7GhRbH6N/QOB2seQfY/GguwHkDdzaGvAJWPEkXtNBLDgVyyY5NBAoFwHMf45l6uHxjzLoa0BGXVIUiKAhV/Sp5hDG2EMil
'@thumb+ 0kAjQH7/MgNcmxf4NSqdyHy+cuLUYk0NUk/1//eiHrOE7NKs0D6a7X691UtQ2hVquVVqs15HQ6cw6HI2M2mw9xaFNoNJpJfJCCmJOnufindIRDI4wwwgAoFL8AR21Anko1gOoAAAAASUVORK5CYII=
