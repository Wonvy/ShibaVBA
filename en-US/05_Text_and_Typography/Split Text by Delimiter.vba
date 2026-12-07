'@id split-text-by-delimiter
'@name Split Text by Delimiter
'@desc Split the text of selected shapes into separate shapes using a custom delimiter.
'@author Xiaowan Briefing
'@icon mso:ObjectEditText

Option Explicit
Option Base 0

Sub bt_TextSplitByDelimiter()
    On Error GoTo hexit
    Dim selectedShape As shape
    Dim delimiter As String
    Dim words() As String
    Dim i As Integer
    Dim newShape As shape
    Dim leftPosition As Single
    Dim topPosition As Single
    
    ' 输入分隔符
    delimiter = InputBox("Enter delimiter:")
    
    ' 遍历所选的每个文本框
    For Each selectedShape In ActiveWindow.Selection.ShapeRange
        ' 检查选择的形状是否是文本框
        If selectedShape.HasTextFrame Then
            ' 根据分隔符拆分文本
            words = Split(selectedShape.TextFrame.TextRange.Text, delimiter)
            
            ' 获取原始文本框的位置
            leftPosition = selectedShape.left
            topPosition = selectedShape.top
            
            ' 创建新的文本框，每个词一个文本框
            For i = LBound(words) To UBound(words)
                Set newShape = ActivePresentation.Slides(selectedShape.Parent.slideIndex).Shapes.AddTextbox(Orientation:=msoTextOrientationHorizontal, _
                left:=leftPosition, top:=topPosition + (i * 20), width:=selectedShape.width, height:=20)
                newShape.TextFrame.TextRange.Text = Trim(words(i))
                ' 保持原始文本框的样式
                newShape.TextFrame.TextRange.Font.name = selectedShape.TextFrame.TextRange.Font.name
                newShape.TextFrame.TextRange.Font.size = selectedShape.TextFrame.TextRange.Font.size
                newShape.TextFrame.TextRange.Font.Bold = selectedShape.TextFrame.TextRange.Font.Bold
                newShape.TextFrame.TextRange.Font.Color.RGB = selectedShape.TextFrame.TextRange.Font.Color.RGB
            Next i
            
            ' 隐藏原始文本框
            selectedShape.Visible = msoFalse
        End If
    Next selectedShape
hexit:         WriteLog "bt_TextFormatClear", Err.Number, Err.Description
End Sub

Private Sub WriteLog(ByVal errName As String, Optional ByVal ErrNumber As Long = 0, Optional ByVal ErrDescription As String = "")
    If ErrNumber = 0 And Err.Number <> 0 Then
        ErrNumber = Err.Number
        If ErrDescription = "" Then ErrDescription = Err.Description
    End If
    If ErrNumber <> 0 Then
        Debug.Print "[ShibaVBA] " & errName & " (" & ErrNumber & "): " & ErrDescription
    End If
End Sub

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAIXSURBVFhH7ZbNaxNBGMYDgt
'@thumb+ 4l3nLa3nPK3yAePHiXijc9ehC8WA2UIC2mEAiJAakHC4KaJqCWCm2xhbKBbehiiGJjBLWVZPOxzW6SzcrGx5nNpIuhHyO6oYf9wcMw887s+77PssP6PE4NwWDwgiAIE36/X3BLgUCApBAmQqHQeZbWIZlMPikWiz
'@thumb+ 1Zlg03VSgUepFIZJqldchms88wJlKp1AxL65BOpxdY/IBWx0SjZbCZg2VZUBQF1WqVW5VKBe122z6fSCQesLQOowVY/V+4My/iWnQVyn6XrQ7o9/vQdR2aptkjj+he0zTt81wFbJdruD63hklSwOLmF7Y6gDrQaD
'@thumb+ RQr9e5VavV0O0OGuEqILooI/6qgBcbn3ErtclWB7jugNru2d3v7KrQuyauzq7g03eVRcfgwKq8i8vhJWJ9GctbX3FlehmP335g0TE4cH9BIu9+DffIOPVUwo34Bm7G19H7adlxVx0o/djHpak32NpR7M2Ub4qOi3
'@thumb+ df4937PXvuqgPixwpmX27DZN0OebRUPPgaaAGufwUnMexqtNOjxO2AprVQJbfW6E1Gb77h7UfHw7o8TtwOGIbxV53xitsBuplWe1gX/yLPAc8BzwFuBzqdDprNJlRV/a+iz6TuHllAJpN5bkfHAPkDf8jSOsRisW
'@thumb+ g+ny+LolhyS7lcriRJUjkcDt9maf/gDNE5orMui+aguTxOAz7fb7imrdNla3PyAAAAAElFTkSuQmCC
