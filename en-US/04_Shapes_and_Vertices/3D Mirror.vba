'@id 3d-mirror
'@name 3D Mirror
'@desc Mirror the 3D rotation angles of selected shapes.
'@author Xiaowan Briefing
'@icon flip-horizontal-2

Option Explicit
Option Base 0

Sub bt_ShapeThreeD_Mirror()
    On Error GoTo hexit
    Dim oSld As slide, oShp As shape
    If ActiveWindow.Selection.Type < ppSelectionShapes Then Exit Sub
    Set oSld = ActiveWindow.Selection.SlideRange(1)

    For Each oShp In ActiveWindow.Selection.ShapeRange
        With oShp.ThreeD
            If .Visible Then
                .RotationX = 360 - .RotationX
                .RotationZ = 360 - .RotationZ
            End If
        End With
    Next
    Exit Sub
hexit:     WriteLog "bt_ShapeThreeD_Mirror", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAGAAAABgCAYAAADimHc4AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAfcSURBVHhe7Z1fiFRVGMDPd+
'@thumb+ aOrGLRg62Grmuw6LoEKVipa4yBUkI+RAoJLeVDD0FBj4VKDz3kg5CxQT0UCfYgGNSDYKCwLumO5j4YiLsrPrg7G0kaWCz+2zv363x3vlm0e2fm3nP/7RnvD2TOOTsyc7/fPfece863d0EYSPeal1Y50toHKLYiCE
'@thumb+ ugOCsQv6xMjIzyW4zBOAFdazZvAClOqq++hJtqIM4IIfdMjZ89wS1GIPnVHCQc9QSfAFiMgIPd3aUObjECowQs73lxheqyvVz1oH62SnTYG7lqBEYJsArFHi42xBG4iotGYN4lqM3IBWRMLiBjcgEZkwvImFxAxu
'@thumb+ QCMiYXkDFmCSjgbS41BEDe4qIRGCXgjiheQ4H3uOqLI+1xLhqBUQJuXhmeASEOc9WPY9NXzl/jshEYNwZMdRYPIIpPBKLNTQwenuq0BrhiDEZuyBC0KYNCbnBAWAVHXJq8Wjbq0pOTk5OTk+M/CJdKVteN2bcBYJ
'@thumb+ 96Rw/NvQHFGZDFvZNXhm/wu3J8eGZ1aUmxYA+qWdoudVdIGRvq3kV8V1lqHRLDw/+buTUQ0NXb/zGA+JyrcyDiDengK/mMw5/uvtIyB+0hFVTPvrU6iU9UxkZ2cnUOjwA37QNE2bXnQy7BH0oYkMXiKb/g13HQ2T
'@thumb+ M9Xj7GVRfvjZgU7zQKPqEuS8scCUPdqzc1/KDHDTrzWwWfkCBf5eIcHgEgYDEXG5K1hKf7SovVZfKjlb2bT3b1bj61srf/g+7nS0/xj1Ol2WUnCNpLEVlJoANeiHZZXSa/UF/iNfU9tqmzZhDv2xfT/i502YkSfC
'@thumb+ LSWlBdAo0b3JQ46Mx+r16eq9UegmZrBXmUa4lDsqVlXYwSfCLyYhxJUGfjUFdf/xZuSgya4tFZz1U/NqRxMlDw6cSjY+cmbSILcAFYDA6eTFrCAmm3zIxTeHtHjMQZfCIeAUQaElBkmngbd/CJ+AQQKfWELEgi+E
'@thumb+ S8Aog2lJBU8In4BRBtJCHJ4BPJCCDaQELSwSf0BLi/DhQAgyWEDr5njzoYWgJQwo52lqAVfMQ9XAuFloDKlXNndSTQgXHLvEUn+A7g7qmJ8o/cEgrtMUBHAh1YFAmOaP1ZEOA9jdA986fHyj9zS2giDcJhJdCBRZ
'@thumb+ FgY/E6FxuCAlq+xw/d4Oue+XUiCSDSlPDn1eFbtLPEVT8u6/yydlbBJyILINKUIBcUB/wkqLbzANZ2rgYmy+ATsQgg0pIw+fvwbXdvFWGnisZBRDxEW32VzuLLYRMGao88yC74BPDrHCvX9tN6+7u1mj9TY+c8/6
'@thumb+ 8OTTdpxkODLjc1xd1jlsX1aWdb0A6a88AuB17PDxB8FTvkYiOOqNjt5bJLbD2gjlZPQHuIthm5KXlKJQsfzP4UZ/B1iV0AEVqCCsRCtAe5mjhdf9n71adu5WpzEgw+kYgAIqwE1XeDBSQG1L1CiYvNSTj4RGICCG
'@thumb+ k7atooAgmYj6jvfgtQXOZqIiQmIOz0Th3oJS6mQaDP0p2phSERAWGDTzMhkNb7XE2cu1A8oF4CndlJS4hdQNjg0xjhpjqmOA11f9esdtM2XWtpTpISYhWgE3waqHXyTLt7+zdSErGae+/XSUUh4VB1tlPv46amJC
'@thumb+ UhNgG6wafZErcEwk1LXNt/HEFQdhxlcH8GEi5SiqKbNxQCEk+9L7SEvs3ruCkysQhIK/hEh2N/re4bdnF1DvXZ26yCmzUXCpKAArfTd+KmptAxoiN+jWuDKbKANINPywdqDv8WVz2AgNdX9G4KnZg1PV6+HOaeRV
'@thumb+ mIbZcvkoA0g+8yO7tKHXzD1HlGKzMu7I1jXBK0BWgE344UfKIKLVPQAUE7ey4LCVoCdIKv/u2JFPyUSFuClgCd4Ce5nhI3uhK4FgotAe0c/Do6ErgUikiDcFMMDn6d0BI0SEZAGwS/TtIS4hfQRsGvk6SEeAW0Yf
'@thumb+ DrJCXBR0CwdREPKQTfKYiWCbAIzR9pFoUkJHgEoID7XAxOSme+FFbLx5EVhNTKjAtK3BKiX4JSvOzQEjIlYHHVj+nJpVbif8YkTgnRBGRwzUdwBlQ39fQEd1cNxW6/J5IkQVwS9AXQB4PckfaAS09FvCut9Srgh7
'@thumb+ g3jCoh37jJXePnmvWO2HEloAi8n+CHJ8Ot0aNqHkEFn+zTF+CWx5qga2PqhPmqMjbyIVddPD1Aomh+FuXB9xB0Z02d7Re4OIdHwOTEuTPq5Uit9ijqA27nwfenlQTVfnpqbOQHrs7hOwZMdVrvqf9yUHWZh+fUoy
'@thumb+ idF/LgN8aVoMYiFe1fuIkib6MQ396TxTe45RE8Y8DD0Ab4ouo9d6N7cuJCovPrdoMeZWMVwHqAHTP0iyXcnJOTkzOfaDoGzGdofOoQ9jpZFdadgjVK6Yb8I6MwUgDdLArAT0HUMiBotqYO5DA92j6tpYi4KPCrMd
'@thumb+ Tv1FXw5/KDamXY8uRMddG/tyqnuNkIjOoB9KdqceHszYYb4GrOXbXtZ/+49lugrOf5QLTV0JSpLnzQ0zT7AMCCYiG1JzjGgVECCihbZj+D0zp7bj5hlIB2JBeQMbmAjMkFZEwuIGNyARmTC8iYXEDGGCWgWqi2XG
'@thumb+ KQms+MywqjBPBfSm0ogVZFaWmaq0Zg3CUIHDEg/LLREG1wcMC0fQHjlqP/+bty/YnO5ccFQh8I0YkgHNVM2XFvVibKp2vvMgUh/gOyK309CGXxQAAAAABJRU5ErkJggg==
