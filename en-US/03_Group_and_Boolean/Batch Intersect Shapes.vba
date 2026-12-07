'@id batch-intersect-shapes
'@name Batch Intersect Shapes
'@desc Xiaowan Presentation - Batch intersect shapes.
'@author Xiaowan Briefing
'@icon squares-intersect

Option Explicit
Option Base 0

Sub bt_ShapesIntersect()
    On Error GoTo hexit
    bt_CombineShapes "ShapesIntersect"
    Exit Sub
hexit: WriteLog "bt_ShapesIntersect", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAGAAAABgCAYAAADimHc4AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAzRSURBVHhe7Z0NiFTXFcfvuT
'@thumb+ OjbiPUglEL+5GGNO5u0kapEnUtuwFLkhJIhIREqjRSpQ1GjFSRkEoa0tJCWlIxkpRY0pCGJBioUMGUpLhLd11TUmro1h3DFp2ZlaxmU0ybxsWZuafn3Dm7cXbmfc3OvNmdvh/o3Hvf7ux759x3P9793/NAedHdHW
'@thumb+ +7mFtllOoBhd0I0E6/9CkdeQ8AD6TOnDxd+EF/tHWuW4EIu5C+T4qUQlwEAIsoMY4K+Ls/B3FEK9ifSg6ckhJftN28tt3EYAcg3EV/i74TxxWoJBjsSy+bd1T19eXkR+uKowPa2roX4Bdye8gA+xTAQikuBpEuQm
'@thumb+ 9MJ/uPSYkrLcvXPQwaXpKsf+zfgd3p5MBzUuJKS2fXejL0cafzJoecp/8OTOj44Y/O9BU7PGTKOqC1Y/0GVHiQDrZLkSOIeHlCJ1q8LoSMvwpADZJR4lIUDHKCUbhyNDk4JCVlub6ze+ECk80U7ih3+NwBcXv67O
'@thumb+ CbUhQ6Wj6naGnveoxO7W0/xmf4QpvyV++SrDMAGyo2PkO/CwoelJwjCzC72Y/xGftzAK+1tq/bJkWhU+SA5va1D1EtfVayvqF2u3wTVcwt8lkxZLBmSboAyyThD64UAC8WKl74TDmgbXlXD3V2r0g2ENQ5e7aj5N
'@thumb+ j3JTkDcEwSjlCTMirJQHDF475DsqFhHcAdrgF8zdaGgFA7OnYlNu8tyToCeXOs0JlWCPcBiK9KzpGsSRzltl2ygQBUz/OoT7KhYB2ATbbdDHbrWmhop+EBPyOJ1AeDSTLiJurcJ6TIP0h3GP2uVwfMfPhB3zhqva
'@thumb+ lCJ9zacpFGfiEC7PHWi7lhSt0kZe6wMZTqp3a/L2fih/mCCwf8YecBBp6k6uaro6RTHKO75ynrwAB8+ebuxfFY7lE7d1FqDXXgC+SQBzieHj55vWRqDrQuX3u/0vqI5B1BVKfpLtmbXhLrnS2TGL9wE5u/Lt9Dc4
'@thumb+ OfUVu/QoodoQnmyqATzErRNLO9XdKOsPEzS+Or08P978w14zOpVN/E6Jn+t/ga6G7wvJNopr5BkjWH+wDPGqFR7Z6Lhi+BrgEQ9krOEeqnuiVZc2jkCe5tP7X5qWXxfsnNea5oakI9RmM0CfUzr6kKmoZeridDt+
'@thumb+ yphqj9Ao/YENR7kq071Aeg1xg+0FPIuQDV8F5JloVGeCOSrDla5/EQNzOSnwaO50zigGQahnw2d8hpnsDlGuL7JVtzNI+vaRa8ZfoJUX6MRkgbg47z5wIXRv4yWnayhmqEmoSNqTN9no88qsXU4+i227oX4dXsPW
'@thumb+ hUnJ/t8OOFej8rrzU8WUvA1R5+mEhN8cTo0nlvNlJ/FxERERERERERERExO5maiNkFacQHwSoccIzXX/0sAVaT5s41N2mjexDUbXRit0px9UE1QbP8UUr8Vc9LvJ56v6+iNWTG6pBYCoPqXs7b70X1D1TmHT/2sw
'@thumb+ 5o7ej6EX08zekpEHNkiJ2Z4ZMvSEnNaG1ff48C80M6nc/limHBz8FAPZdektgfdBbc1tm9zGDuBBnRQUOFvUbhgdHhwaNSUAKwHAW1OiH5YsgJoNXqWi3PWfljU+5ZMsAPpKiOYC9AYlOQ50AtHesGqcVYI1lH7C
'@thumb+ ocqO2ZMwMl6yp0x6sdki4FII4I+yRXVbi5MU25wdlhfAZ6DGZ/71eWYvWnPozP8B0CBk/Y9fdp8JLkqkLSCaxAruIOnzx5/m9+FsjDhA3acinrTxmYR38qkklYc6X1kekKPA0KQ1t+Y/gJJHVYLAIL9e8GYBu37Z
'@thumb+ J2BLSuWIHX3Ll+SktLdwAslnQoJHTuRfrwofGsD6wfoo7Vs1m08hylKnKCNniQ+z+btiUh0dyx9j66wvskO3tB7JKUM1ZhoR6wo6iggKL+L/sEJ0N1gEb9XUnOaqiZ8NUR864dwPzXKPk6ryAWSn0Cag/PIYDmAD
'@thumb+ RKcgN708Mn75BMxdjVJ5390HZGblCNQgX7UeePxRLzx2cySXKipaPrHI1MbpBsGSq7Zt4WhVpvIOPyyNGzmTUAd4d2B1Db/5Af49NwbXUmOfCr0TOnRmph/FrC6+u8jeoKxDtYTSjFjmg03aE5gGbV3mozgMAi3N
'@thumb+ kIr6WTYR+RrCPU9PTowG1XhdBw13O0BZ/FfW3Cmwtw/+BtW1jG0sTgev0awSJaSTYEAOAqAGNoIuaufKMOseF0QWFB/cC7kiwPqssajPq1ZEvg3Swa8KeSjQiI1vHXyYqOFZhV5zp1dqCXPLWb3FX8KLYwItkS1k
'@thumb+ aFRoSfrLK6cLoTuGKzzdn2dhTEwz6aUHyVCh+nnvkpKtrLE4x6bmBuFPgRdD6bW0lW3ym23a9NvoNtzsftgkwYtHasO0F/znXBJT08EMr51GoiVgmhPoqIKCVyQJ2JHFBnIgfUmcgBdSZyQJ2JHFBnphzAa5Q0Vt
'@thumb+ /c0r7uGQ4txgsocihipnA8DrZtR9ePWRVxrW2tA1icZZqy52ii9AoA7OG4bgmdPVeP+DmNBgcnabmYzVjbKvUkqyLisWymtb3rUT6uWSCFgH8oCVcDsJAD3/FxKYkIiN34aODIdNuy8oL+O8giBa0x9gQbW44VY5
'@thumb+ 0QK1FzRfgDr2b3kaEdK7BWsEvzspjkywKAd0oyIjBeQbCgx3sUhGo9yyck1xgg+gzeVHs0nYx7XASAuK+wlHMElgWW9Hd1hO8A7wUXrZ/1o5ec7bQtv/0GjcZPZMjQFqE0av0nSbvRzBsRuNee1DQGBT3C4tSSwh
'@thumb+ xn/Qaj48fplvZWZyC8IcmaY4P28TjV923JS5cAVEOwH0z+QOrsu+fliCutHV0cM/rhQq48NCDw9V1+AcTFjiM8B6iinM4kB1ZKdkb4uWZtt+UAOC7Ml1BQt62ixGMIsb/b7UVVglepqvkvqPEtgP5tUQXsKCizJP
'@thumb+ 4T+ggeRYouEJV5xc9jC1ToLtGYHQzpzxK/lXQoFIahLLXOmy10/wWWWlPTtYhDvkjWEb6wkvg8swm6doNmU9jisKl5QEGTCY9LNhAcb0eSjtgLA5i10beo7d8Z9rZcpmgiZl+QgLg96J3AwY4k6Ypt6hBnVQRGq9
'@thumb+ ExuDVz9mT1mx5UrnahQUeyyAFMOnnycGHTAXrqGi2oRmJX5jnugy2Cmrp8LreJRxpSUld41KVBra2J8Qkw5gA7WLIl0EDhNzFJF/HJxxcuf3LLja9+8VPzEYLqpB90iPOM4zRm3pL65599Rxn8z78u/PtL1934Mi
'@thumb+ by/J1fBxU8YnsVGCLrP63nx3ekhvqrOvS9lk8+Hh1ftLjlIiW/Tc1vUWUn579JLcJesq039pUmiKvIZd9gmTmi3eZ/Xs9P/HImmyjsrplY7mE6my7/wbxnAEISUL3BkkApCYW29q41VJG/TydwA13rhFH4chSfLi
'@thumb+ IiIiIiIiIiIuL/F18TsWrDYiWTVyswpsdi/431Ntr21HJwGAMFehlZfCK1NP7e5CQsVAfwujKa7BGall+ruBuFvPlWI+yQL4dc80t0zdcKG0aNMjs5llxoDmBpSxPmBilZEg2Rd5SjNt/k+BBS1BiwJvRS9m2q56
'@thumb+ XrJRwUUcMdJU9Da0WTyfHaaNlQlLwerVE7x66bozRfvHp/WeMzAHFAtSM0B6CXwg6hamvLswWttGuAElRqTWgOoLbOfdUM1E22o2og2MCSdCS8O8DHm4lMrA6BW2sEP2r3igpJTVAuvDvAmD9K0gXY1QgKPCYeyz
'@thumb+ 0vSTeGQnOAfefw9HgU06Bmqp0VeDxPkKI5B1eglo6uI3Qt3rJ+UOGEBpjET7iCKVCNUMedBAV9NGD4XeBXS7Hi71J2G/3+1MtKUeFi7os4BA99FgsP7EqVORRYGVEYaj6ECHfSd67hvkyOuMJrxRoSXwnXAbwtB9
'@thumb+ RByQYAxxXqrelk/zEpcMW+sxjt69mDRWAv3KGPsDChUOCOLKkep6RH9OFSqIM+nBke2B5aE8Skl8ZfoD9dwXosC2rNa35HSWR8Dg4bPPx9QXb5PO+ZKxS4Q8Z/hj4CG58drQEPcTJUB1hZSjZX8tY+XwAsNBq+Iz
'@thumb+ lHRKsa3CiTkBMMqO9JzhFbGRA3SzYQHJZzMg5TuA4g+DWCwOKvSvCh4EY0M95eC4DeoZXtg7UKJDWojmaSAz+XXPgOYGwgqAoUeMQF+awtHoq2ikF864qOb5GcpS4OYKwCz+Bq3yq5QrvpqcDLYYI6auc4bX5g3Y
'@thumb+ 4kHeGXXAc5d/rZ3XTNd09/P2fdHMDwI2j7nnfEX3gaDeBxP/Hr5O2vuwu54LBizYqmvKD+TGvc6iY9tMdQvUAOXTkZomw6oQ5DvWAFGXWAd9Gp30mnJu09jpHx95Z7/Ycbdihq4Em6Qr/R2ofIYIcySxKHgyjW7P
'@thumb+ N+zO6jjnXy77BDhgBVH8yn+YurclCp/wEOQ1u5+n2PdwAAAABJRU5ErkJggg==
