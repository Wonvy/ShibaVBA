'@id table-to-shapes
'@name Convert Table to Shapes
'@desc Convert the selected table into individual text boxes and lines (hold Shift to include outer borders).
'@author Xiaowan Briefing
'@icon mso:TableInsert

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

Sub bt_TableToShape()
    On Error GoTo hexit
    ' 声明变量
    Dim shp As shape
    Dim tbl As Table
    Dim cell As cell
    Dim i As Long, j As Long
    Dim leftPos As Single, topPos As Single
    Dim cellWidth As Single, cellHeight As Single
    Dim txtBox As shape
    Dim line As shape
    Dim slideObj As slide
    Dim borderColor As Long ' 存储边框颜色
    Dim createBorders As Boolean
    If isShiftPressed Then
       createBorders = True
    End If
    
    ' 检查是否有选中的对象
    If ActiveWindow.Selection.Type = ppSelectionShapes Then
        ' 遍历选中的对象
        For Each shp In ActiveWindow.Selection.ShapeRange
            ' 检查是否为表格
            If shp.HasTable Then
                Set tbl = shp.Table
                Set slideObj = ActiveWindow.View.slide
                
                ' 获取表格位置和大小
                leftPos = shp.left
                topPos = shp.top

                
                ' 创建表格边框线条（如果需要）
                If createBorders Then
                    ' 创建外边框
                    ' 上边框
                    Set line = slideObj.Shapes.AddLine(leftPos, topPos, leftPos + shp.width, topPos)
                    line.line.foreColor.RGB = borderColor
                    line.line.Weight = 1
                    
                    ' 下边框
                    Set line = slideObj.Shapes.AddLine(leftPos, topPos + shp.height, leftPos + shp.width, topPos + shp.height)
                    line.line.foreColor.RGB = borderColor
                    line.line.Weight = 1
                    
                    ' 左边框
                    Set line = slideObj.Shapes.AddLine(leftPos, topPos, leftPos, topPos + shp.height)
                    line.line.foreColor.RGB = borderColor
                    line.line.Weight = 1
                    
                    ' 右边框
                    Set line = slideObj.Shapes.AddLine(leftPos + shp.width, topPos, leftPos + shp.width, topPos + shp.height)
                    line.line.foreColor.RGB = borderColor
                    line.line.Weight = 1
                End If
                
                ' 遍历表格的每个单元格
                For i = 1 To tbl.Rows.count
                    For j = 1 To tbl.Columns.count
                        Set cell = tbl.cell(i, j)
                        
                        ' 获取单元格位置和大小
                        cellWidth = cell.shape.width
                        cellHeight = cell.shape.height
                        
                        ' 创建文本框
                        Set txtBox = slideObj.Shapes.AddTextbox(msoTextOrientationHorizontal, _
                            cell.shape.left, cell.shape.top, cellWidth, cellHeight)
                        
                        ' 设置文本框内容
                        txtBox.TextFrame.TextRange.Text = cell.shape.TextFrame.TextRange.Text
                        
                        ' 设置文本框字体、字号、加粗、斜体、颜色等属性
                        With txtBox.TextFrame.TextRange
                            .Font.name = cell.shape.TextFrame.TextRange.Font.name
                            .Font.NameAscii = cell.shape.TextFrame.TextRange.Font.NameAscii
                            .Font.NameFarEast = cell.shape.TextFrame.TextRange.Font.NameFarEast
                            .Font.NameOther = cell.shape.TextFrame.TextRange.Font.NameOther
                            .Font.size = cell.shape.TextFrame.TextRange.Font.size
                            .Font.Bold = cell.shape.TextFrame.TextRange.Font.Bold
                            .Font.Italic = cell.shape.TextFrame.TextRange.Font.Italic
                            
                            .Font.Color.RGB = cell.shape.TextFrame.TextRange.Font.Color.RGB
                        End With
                        txtBox.height = cellHeight
                        
                        ' 设置文本框边框
                        'With txtBox.line
                            '.Visible = msoTrue
                            '.ForeColor.RGB = borderColor ' 使用表格的边框颜色
                            '.Weight = 0.5
                        'End With
                        
                        ' 设置文本框填充颜色
                        txtBox.Fill.foreColor.RGB = cell.shape.Fill.foreColor.RGB
                        
                        ' 设置文本框不自动调整大小
                        txtBox.TextFrame.AutoSize = msoFalse
                        
                        ' 设置文本框的对齐方式
                        txtBox.TextFrame.TextRange.ParagraphFormat.Alignment = ppAlignCenter ' 中部对齐
                        txtBox.TextFrame.VerticalAnchor = msoAnchorMiddle ' 垂直居中
                        
                        ' 如果不是第一行，创建水平分隔线（如果需要）
                        If i > 1 And createBorders Then
                            Set line = slideObj.Shapes.AddLine(leftPos, cell.shape.top, leftPos + shp.width, cell.shape.top)
                            line.line.foreColor.RGB = borderColor
                            line.line.Weight = 0.5
                        End If
                        
                        ' 如果不是第一列，创建垂直分隔线（如果需要）
                        If j > 1 And createBorders Then
                            Set line = slideObj.Shapes.AddLine(cell.shape.left, topPos, cell.shape.left, topPos + shp.height)
                            line.line.foreColor.RGB = borderColor
                            line.line.Weight = 0.5
                        End If
                    Next j
                Next i
                
                ' 删除原表格
                shp.Delete
                
                MsgBox "Table converted to text boxes and lines successfully!", vbInformation
                Exit Sub
            End If
        Next shp
        
        MsgBox "No selected table found! Please select a table first.", vbExclamation
    Else
        MsgBox "Please select a table first!", vbExclamation
    End If
    Exit Sub
hexit: WriteLog "bt_TableToShape", Err.Number, Err.Description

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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAI0SURBVFhH7VZdy2FRFPbL5n
'@thumb+ Zu5lLm0meEO2pquFCkVzkJlyLFIeXmvecPKC4QxQXy/RmRfFtjve03ZzrrvGZqRM371FNne9be6zl7Lfts2SeeBgqF4ptOp/upUql+3JOYQy6Xf2Fpr9Dr9a8ulwtsNttd6XQ64WIkwNJeYTAYeLvdDhaL5a5EE2
'@thumb+ q1+oWlveLhBjQaDW+1WsFoNJI0mUxgNptJTchbMWhCqVSKDQQCAb5UKkGhUCCZy+Ugk8mQmpDZbBby+TypIYvFIjgcDrGBdDrNww1MJhP2JI3pdMqepBEMBsUGksnkhwZ2ux10Oh02kka324XT6cRGNHw+n9hAKp
'@thumb+ X60MDxeIRer8dG0uj3++xJGn6/X2wgEonwi8UCxuMxjEaj34i/YfJKpULqQlarVRgOh6SGc2ezGbxcwNJeEY1G+dVqBfP5nCROrtVqpCZkvV5/S0Jp+ILL5RI8Hs8TluDpm/BwOPyzHSANhMNhHmuHC1Bst9tQLp
'@thumb+ dhMBiQ+jsxBneB0nAuniVut1tsIB6P87jN2+0WNpuNiNg8jUZDUn9ns9mE9XpNajgXc3Ac9/c9sN/v397sFrBM5/OZjWiQJXh4Ez7cQCgU4rFBcAGKrVYL8GtJaUJiDDYspWF58EQkmzCRSPBYO3RPEZsIF6Y0IT
'@thumb+ EG/7KUhsQcz1mChx9EsVjslemSwA/SLfzJpcXr9YpvxZe73PeLMw7dUcTDA5uH0oTEGIylNEZOq9V+ZWk/8d9DJvsFQLc6mCeAiMcAAAAASUVORK5CYII=
