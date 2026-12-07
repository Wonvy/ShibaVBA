'@id batch-fragment-shapes
'@name Batch Fragment Shapes
'@desc Xiaowan Presentation - Batch fragment shapes.
'@author Xiaowan Briefing
'@icon layout-grid

Option Explicit
Option Base 0

Sub bt_ShapesFragment()
    On Error GoTo hexit
    bt_CombineShapes "ShapesFragment"
    Exit Sub
hexit: WriteLog "bt_ShapesFragment", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAGAAAABgCAYAAADimHc4AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAeLSURBVHhe7Z1/iFRVFMfvuf
'@thumb+ NG15Dwj1o22h8moaMtmdCvbTdGQVFIMcEoSclIkBDRP/rD/giN/qgIoqglJCHFoqAgxf4Q2mAHdtuKoKRlXWVBZ3eiNRdawdzRee+dznlzZ13b2Z03+mbuneV+YHfuufPrvfu9795z33vnDIgitKxMLsLrua0IYr
'@thumb+ MQ0KqqBQhcSP/vUeYdgUJcVMU8KMbp80epvh8FHssM9vWrZyKhZUWywffdnQC4HgU0UFVd/hnaI8R7BADtWxTgGH3+VWWQiUMg4OSEdI5eHkjdrFfcKkAy6TT/7e6nBniL3jS5gZr4Kuc5e/86nxpT9u1B+9R0KX
'@thumb+ eQdvQANbKjaqsP4lX6/neH6513RCrlqtopAnDjX3K/pppnVY126GgYlOCsSQ+kRlVVWdy7IrlwgZ+jfYINqko7iNglZXxHYZ9kUEtQzz9uUuMz1DsSiO733JCqKjzUoRZg7pRJjc8AwFrE3Je8fWwHAjQte2onPb
'@thumb+ zAZQNprUP3M1UODR3NH9HurlamYcBq6vAHghJPuP713AVSZlHwnKEAirb0YO9PypyVxkRbqwT5hzKNhObZrOvFmyRed7eb3vgMeWT7VLEkUsg9qmgs7OQ40t0lkdwyVWc2iFvvW5os7QIHYytuV5bRAIgXJSnBPr
'@thumb+ H5kAs5D9zJNclMtIxmG+m1Efn0lYW8vIXQtLz9Ankbi1XdDGA3LS5SyogcGt9XhvHAwBdr0ud6u5VZlJZlTyxG6VxQ5sygOEHD2hllRQ4tKpP0f1YngBejoQSgF745crb3kDIjh70wkFDS04lSAPTx5ZFzPx5VZu
'@thumb+ RQux6idj2ozOLQ4mxyHWDRAA2VVgDN0CRcavy3VBJ7BGjGCqAZK4BmrACasQJoxgqgGSuAZqwAmrECaMYKoBkrgGasAJqxAmjGCqAZK4BmrACasQJoRgZ37dYKMRxXpTmDRIA7u/27mnje3BIA0Q13XxDfQ4N4Ul
'@thumb+ nRI6GdtmGXsmYEfPeB9Lmfbw3s+B+hb0sR4ojwsVeZkQMAm0vd6xT6viBTCCUAR/fccP9RptGwABIQM8o2nnRDXcltTZ9JjdfKvAYoXJ4DflC20XBkydTQntmBLlUwnS7p53JHeDJQFcaCgJ2qWBJfwmFVNBoa+o
'@thumb+ /JP4d+ydCM8bmqMxJE8Xumft53yixJZqDnNAoMFcyhDcTTHHASLMQmwNlLD79y2TRo6BmX6G4JP/zkkb63jd5tpItNk+8gzI/T9qmVMMeverncFn6CbVPgxicXdVMpz6cY/B7w4bngM0wCxZD0/C2Bs0BMnorgoS
'@thumb+ gLzmN06IY+1CsJDzsSvVUjA709qqps+FZ2/gwqGnJ0Y3fOd9rS5/smOzrNA9NpWtHeQUrtozdsrHbANns7POEGY36Zw85sNCc6NtL0vIfmu+qGrZKDgyBOI8hOnptU7SRFBSjA8bl3edlIUhOEIfDzI2z0oiSTTh
'@thumb+ DGVC3q6sYLw43FYrFYLBaLxWKxMLMuxBi+wiSy2YpnU7kWqxsrllOtEnDSj3mQrVg+CddDNzjLHIKiArQsbUtgTG6lZTRnUnmSlu/VybUWXMmCLvq+zuGzPZFeVGle3rGWvuAVRFwNUNUEJSxED4LoLHZea5oATY
'@thumb+ n2/SDwvao1+kwg9niuuy1sT5qRZJC0721q9NdUjTZQiG9cz3l1aiLCSQFMTHBHmzyGAFtu94xoPlVl7jg1PvV+M+BT/lMTEeYFoF7SfMm8BHdM/oKMt6rcawL3P/h4Yywe76Ni9U68hYRFoCPhaT4SgusBfIia2P
'@thumb+ gMp1Pzwfm2kGUwLDHH+ZQejGt8hnp9wom5nwRl9gicWG7EgESts4OwaXiwJ9TFouDcP+ApZRoLJyKU8Zi70/jGD/BDJ+JDwJdU0WjIM9pNQxA+o2yz4SEy5DAEiEYOp0V4VKKAmskXFOZKVpBlt1aS9iE22ptzK0
'@thumb+ SYm3OZGkvaF6EAJiTtIzhAw/isuQU8kDUxtJSDZD9blY0nhrJqd2hUi8kbsyx6sAJoxgqgGSuAZqwAmrECaMYKoBkrgGasAJqxAmjGCqAZK4BmrACasQJoxgqgGSuAZqwAmmEBaiZf0FxEohDGp6qZy9ghSDMhc8
'@thumb+ bZH/MslzA/5slAU6L9NwDxiLKNJlIBjADHJHW/mpmEXS83pIozk60b5Z8LV5bhwCj/oHPFhpYo4TxGYcKV0ulUlvbphDKNhvapW+Y852gt9BjOt6OKJaE55UNVNBpEPCw5TIZ6zBuqzlCwu1iyo5ngZHg8ySrTSK
'@thumb+ jTf5wZ7OsP3NDheucD3sngGfPIAOQT3JXDhHR20EN/3jILjhHLQvx1LufXAamUOwHxTRwaGtiGQBt6ETx/XSGisBw46BvAWce551SVKfRzlGQhKD0WVBHXLqdvXHloyfG7//UREDsEgNZFGo2PXa4fX5853zOsqs
'@thumb+ rmyuX01fn1S75w0G8mV/thVa0Hzh0nxPtyIr4tPXQzhRmtwabDIZ4yHueAiefpT8WPYUNFYsmCpHYQeDecS5keumijjgXjeIQ0JtpaAWA3IGygBVgQ6kQdrZE6WuQB6XmnBgpHLXlleAJ87/D02AYh/gNRiBsqVa
'@thumb+ 5TkAAAAABJRU5ErkJggg==
