'@id batch-combine-shapes
'@name Batch Combine Shapes
'@desc Xiaowan Presentation - Batch combine shapes.
'@author Xiaowan Briefing
'@icon squares-unite

Option Explicit
Option Base 0

Sub bt_ShapesUnion()
    On Error GoTo hexit
    bt_CombineShapes "ShapesUnion"
    Exit Sub
hexit: WriteLog "bt_ShapesUnion", Err.Number, Err.Description
End Sub

Function bt_CombineShapes(ByVal oType As String)
    On Error GoTo hexit
    Dim oSld As slide, oShpA As shape, oShp As shape, oShpR As ShapeRange
    Dim oShpB As shape
    Dim oCount As Long, i As Long
    'ShapesUnion
    'ShapesCombine
    'ShapesFragment
    'ShapesIntersect
    'ShapesSubtract

    If ActiveWindow.Selection.Type < ppSelectionShapes Then Exit Function
    If ActiveWindow.Selection.ShapeRange.count < 2 Then Exit Function
    
    Set oSld = ActiveWindow.Selection.SlideRange(1)
    Set oShpR = ActiveWindow.Selection.ShapeRange
    oCount = oShpR.count
    Set oShpA = oShpR(oCount)
    Debug.Print oShpA.name
    
    ActiveWindow.Selection.Unselect
    
    For i = oShpR.count - 1 To 1 Step -1
        With oShpR(i)
            .Select msoTrue
            If .Type = 5 Or .Type = 1 Or .Type = 13 Then
          
                Set oShpB = oShpA.Duplicate(1)
                With oShpB
                    .left = oShpA.left
                    .top = oShpA.top
                    .Select msoFalse
                End With
                CommandBars.ExecuteMso oType

            End If
        End With
        ActiveWindow.Selection.Unselect
    Next
    oShpA.Delete
    Exit Function
hexit: WriteLog "bt_ShapesUnion", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAGAAAABgCAYAAADimHc4AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAZdSURBVHhe7Z1hiFRVFMfvuT
'@thumb+ uzTGHZh11baHYmwXJmMTKocGekVfCDhEEfNIgVQjAyqA9BEWJRUFFSYWDglyRDIoWggkA/BDrmqpWBsbK7xkLOzoKRE2mIu+6+fadz3x6Xpp03b4x5987Mu78PO+ecebBv7v/d8+5977z7QASQTg8kMDGzSUjII4
'@thumb+ pVAmAFf7UYxLsA4C72dDOJQjhs/5dpQDGGAs8DyMLEso7jolDw21YrvgJ4DX/77BtkbqfNuuaj7QEi/g4gDkBnfHfxl8IVDhuhqgDJTP8qCfILMlfNR9oTTwjEFycunP6SQ9rp4M8FerO5HVLAYUo1SQ61LZQul9
'@thumb+ Cfp+7sSt34u1w6yWGtVAiQyubeBQHv0U51cigSUDrasLQ7NXe1XDrBIW0spKBk39qNEvEIu9ED0UEJ60sjQ1p7gidAum+gB3F2mNy2OtneKjSKuig7Yw/pPDFL9Yca/9WoN76CjsZ73RvODna1AGJgIJb6Y/ZS/Q
'@thumb+ JgGQVcY6cloIaN0Ud9gwoU4xNjQ/exFzqQzPY/KYX8iv1anHeF+/rk6Omv2W8p0ivz61wpPlVHOYd8AVesL14YOs5uqEgQcpBtf+iomIJYf6s2vkI16DTEHlB5nkO+kFDBbdIgJJ0ANrDtC0jccnmk0FJppxrqN0
'@thumb+ hXbGPXF0Cxjs3QkUHXbtQRUxw5dY7dlodTy+S8Vx0E75yhBW8UFDVqXLTTTiQFaCasAIaxAhjGCmAYK4BhrACGsQIYxgpgGCuAYSIpAAgMvCCnC9sDDGMFMAyksnlkuyrqamhpdGg5u21BKps7Rj/d95IzCpwGIc
'@thumb+ 6wWxeIwgGASUR1xxB/FhLPTo6cGeevfYmmAJncEQGwkd3QIFHOkZD7YSr2SbFYmOZwBdFMQSDG2AoVALGa/tdevM0ZVmU/HK4gmqMgF75hUw8gVqiaK8o2L3NkgUgK4N0VQzzKrk7e783k3mLbI7KjIMC551VxLr
'@thumb+ vaoBP1a/9OR5EVoHjhh4tCwhYSQXt5ukT34D0rHvXqlCIrgELVgaJ0HyHz7HxEF9DVEYvv8qwoDkOrkVrZv1mAHEQQGXIT81HsAQFsNxjEazAV77YCNBiV3wFxXz0VeOjitkinoDCYHDl51KvAo0kYh/wBMWgFCA
'@thumb+ GvAk/iNkozNeuPqJesswKEBFcT1r6eBBCzAoQJBFfgWQEMYwUwjBXAMFYAw1gBDGMFMIwVwDBWAMNYAQxjBTCMFcAwVgDDWAEMYwUwjBXAMFYAw1gBDGMFMIxarqbmMjSqvKJ3Ze5hdi0NRiJAcJGqhIPdfQNL2L
'@thumb+ M0EAkIn7HtC/WCTMJ1vk/35VZzyNIgeNE+5zeyb2mlXFUxx2ZVSLQybVWR3lBAGQSOu+Dur+fxnVYn6FEoBbWTWq44/yYZaqFuPahFUgEOyM7YK6YXzw6TegTwRkHOXOxjrbXyADESfDvOOMPp+/tVMWxk8QS49G
'@thumb+ uhrGrlg0rpQiDpSjiW7Fvj/06CNmdhHuCtmQywk11tAEAPoNzDbuSomIhNjA59gChe0t0TQMCm3r78WnYjxaKZcGls6CO1irj256dQPMNWpFgkgEKlI8eNqxr3nUHDzcaBbf22Dj+8YWgQ3lMfLg7Sxmv+76KmgJ
'@thumb+ hUox92F9GOT+LUPQ/QQfD6DNEUoGoKsujDCmAYK4BhrACGsQIYpmkE8IapEaR5ekCNOUI7Y1OQYawAhrECGMYKYBgrgGGaSoCby3hFiaYSAOIdbVOBx4Vsgfc4tAmAGLwumxRyb/rBgZovlmsVEq6zjw6p2i9IRT
'@thumb+ GurwegOMxWLZLuzOyRVi5VUQdQKpvbAyC2csgXBPG5thsyilQ2P0wfwbceVVEACP83WyNcoe9NFXQlaAd62F4E9fSMqvRg1x/6jXOOs1yvAJn8C9Rwe9mNNCjw29LoqSe0noRn3dghE6vVNh1eD4fdytQqgKrAkw
'@thumb+ hPezsQYRDgHa8QjujwIhq5+mfp4tKu1F+Uih7nULRAPFoaO/Use/oFUFwtl35c2p2ao515jLpiU81FQoUaf0rGt1y/XJzhiBkBFCTCiTuWpX+indpEo4ZwlgduIujc93bp7vhz189WvklD6yioGqoyWmLHLtrDzd
'@thumb+ Qb2u4xKGr471DKD9WKuhyqwLgAN1FT9wTObgX0Xqi/pqXvkNEMl4aZhyTO7feWyfdFiH8AmEUhdkFJdq8AAAAASUVORK5CYII=
