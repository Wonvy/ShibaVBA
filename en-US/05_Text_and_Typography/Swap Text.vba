'@id swap-text
'@name Swap Text
'@desc Swap the text content between two selected text shapes.
'@author Xiaowan Briefing
'@icon data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAABAAAAAQCAYAAAAf8/9hAAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAACeSURBVDhPnZCBDYMwDASZpHsgRuxsnSlwr9iYxG6jvnRqGv5Pgu
'@icon+ 049laxraSX+R2R4PX+GC2ctVUoMugFkQgeY/AEgRcHgYsjGpMFgd8HZkFCFGgUzxoTihU8D6PILfiVZAyzgMuhJJZzlUtB9nqGCuQqPz6SnUkv28eNlAL/Tygy6HeiEkzwLAhcnAlGVCT/CFQCYoKEW/AtFHP2dg
'@icon+ KQsSFuxYY5vQAAAABJRU5ErkJggg==

Option Explicit
Option Base 0

Public Sub bt_SwapText()
    On Error GoTo hexit
    
    Dim oShp1 As shape, oShp2 As shape
    Dim oText1 As String, oText2 As String
    Dim oCount As Long
    
    
    If ActiveWindow.Selection.Type = ppSelectionNone Then Exit Sub
    
    oCount = ActiveWindow.Selection.ShapeRange.count

    '选择组内
    If ActiveWindow.Selection.HasChildShapeRange Then
        If ActiveWindow.Selection.ChildShapeRange.count = 2 Then
            Set oShp1 = ActiveWindow.Selection.ChildShapeRange(1)
            Set oShp2 = ActiveWindow.Selection.ChildShapeRange(2)
            If oShp1.HasTextFrame Then oText1 = oShp1.TextFrame.TextRange.Text
            If oShp2.HasTextFrame Then oText2 = oShp2.TextFrame.TextRange.Text
            If oShp1.HasTextFrame Then oShp1.TextFrame.TextRange.Text = oText2
            If oShp2.HasTextFrame Then oShp2.TextFrame.TextRange.Text = oText1
        Else
            Exit Sub
        End If
    Else '选择图形
        If ActiveWindow.Selection.ShapeRange.count = 2 Then
            Set oShp1 = ActiveWindow.Selection.ShapeRange(1)
            Set oShp2 = ActiveWindow.Selection.ShapeRange(2)
            If oShp1.HasTextFrame Then oText1 = oShp1.TextFrame.TextRange.Text
            If oShp2.HasTextFrame Then oText2 = oShp2.TextFrame.TextRange.Text
            If oShp1.HasTextFrame Then oShp1.TextFrame.TextRange.Text = oText2
            If oShp2.HasTextFrame Then oShp2.TextFrame.TextRange.Text = oText1
        End If
    End If
    Exit Sub
hexit:      WriteLog "bt_SwapText", Err.Number, Err.Description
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

