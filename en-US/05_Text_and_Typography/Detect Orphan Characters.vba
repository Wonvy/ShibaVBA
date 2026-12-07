'@id detect-orphan-characters
'@name Detect Orphan Characters
'@desc Detect single orphan characters left at the end of wrapped lines in selected text boxes.
'@author Xiaowan Briefing
'@icon mso:VideoInsert

Option Explicit
Option Base 0

Sub bt_LonelyText()
    On Error GoTo hexit
    Dim oShp As shape
    Dim oCount As Long
    Dim oLength As Long
    Dim oRng As TextRange
    Dim oRect As shape
    Dim dOffset As Double
    For Each oShp In ActiveWindow.Selection.SlideRange(1).Shapes
        With oShp
            If .TextFrame.HasText Then
                oCount = .TextFrame.TextRange.Lines.count
                If oCount > 2 Then
                    With .TextFrame2.TextRange.Lines(oCount)
                        If .Characters.count > 0 And .Characters.count <= 3 Then
                            '.Characters.Font.Highlight = vbYellow
                            .Characters.Font.Highlight = vbRed
                        End If
                    End With
                End If
            End If
        End With
    Next
    Exit Sub
hexit:     WriteLog "bt_LonelyText", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAFOSURBVFhH7Za/aoNQFId9mq
'@thumb+ 59jgytm6AQ+wbJUAguKsGhEtAmg7g6WFGqLg4ZA3kC/2DIMyRxiFnE5fQqdygFsXBbKPR+y70/0Hs+znIOQ6F8hWXZe1EUH3ien3AcN+nO6XTanyRZEIRHxB0uM4xt2+9VVcHpdILlcgmbzQbO5zNxvlwuoGmagc
'@thumb+ sME4bhG2AURQHLsnAiz0hGx2WGQR+5x+MR0jQFwzAAdQTyPCfKRVHA4XAAVVVfcJlhHMdx67qG6/UKbdtC0zT9nTR3b+q6Pi7g+76LO/bjmKY5LuB5HhWgAlSAClCBfy7wm8NovV6PC3zeB3a7Hez3e8iyjCh3+0
'@thumb+ FZlt/fB263Wz/DF4sFrFarfpaT5u5NdB8XCIIgxh3rf0ZCOJFn1N1XXGYYWZaf4zjeot0wmc1miSRJCcoJaY6iaDufz59wGQrlr8AwH6M4jc9OjUJaAAAAAElFTkSuQmCC
