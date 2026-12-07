'@id batch-union-shapes
'@name Batch Union Shapes
'@desc Xiaowan Presentation - Batch union shapes.
'@author Xiaowan Briefing
'@icon combine

Option Explicit
Option Base 0

Sub bt_ShapesCombine()
    On Error GoTo hexit
    bt_CombineShapes "ShapesCombine"
    Exit Sub
hexit: WriteLog "bt_ShapesCombine", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAGAAAABgCAYAAADimHc4AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAn6SURBVHhe7Z1/aBzHFcfnza
'@thumb+ 3kszE00DRVqe7klhDdGadJIWkjnYpsmhAbXOKAChEYktKENjQmDamhJg1JSMGFkjolMWlJTR2ckpS6RIWWFmywRSQ5/fFHCkKSE4N9kkJUu1AFBFJ8e/v63t6TLPl+7OxpV7uS9wPyzRufRnvz3X0zs/fmLagafG
'@thumb+ 5779Z0udQHAA8gqDulWoHCrfTvzWKuClTqkhQroJql9meofhQVvjE9cW5U/qdpsvnu/YjwNB34TWxT+5cQ1ZDG8rHi+b+v/PtNkO3s6kNN7Stoo46co+PmNi9pUMeKYyPvV97VmCoBsrnCE9QbhxUAdXakvF0qWw
'@thumb+ c+/mDwv2L7IpsvvEUvD1Wsmhyn9g82234mX3idOu9RMaugE+mkButAcWxwRqpqck2A3l4rc9l+iyr6pCZy6ENM0IfY5fUhrieb636UTqDXxawLIs5oB3cVPzg3IVVGuCcpqFfErAtf5brs7GnUvpZXlb1sn4hT5z
'@thumb+ N0PDlE+xS7RKkyAhX8QIoNIRfb5mg409H59W1SZQS5mmek2BA6/m1u+9t726SqCleATGf3I/TS6HKNkh1ptH8rZW/oSiZfv0MsT1gEhNRrYnrD7dPviOWJKzKW3hGzCui4o/cm59PSRXqjO1DFFUDVVZwYfk/Mhm
'@thumb+ Ry3f/z+3kc5Tw4PX5uQMyG0PhC3sUf9drX+Km9P+6dz9Bs7EkpmvAveTUG0MxtMeSCjE6E5dRrXyPg/VKON4h9X7it12wKrOEFer8tlhHkr3dK0RPqtKd8tw9wb/v2e24Vcwmaspr7s0gBsFrBNvLtU2PDQ9RB/T
'@thumb+ TLmZUqb6h908GYXaGj9bd8tU+kyql2KS4BNJ+9yKO12HXAszSzGBQjcMi/30Gn4D4x6wKO2lU8P3xWTE/c8e1q6SG6/O83a9/+kp8FGl+RliYXTkNzs8dvJACNOC9MjQ8/L2bg8CwMNHjOdPwKsIhx+4BfNV3BLm
'@thumb+ c1x7+0Dkggyms/GUkEiBgahL38f0KYJFdAxCQCREwiQMQkAkRMIkDEJAJETCJAxCQCREwiQMQkAkRMIkDEJAJETCJAxCQCREwiQMQkAkRMIkDEaIU4J+WECNAI0FR49oYE1IKU1gyzuCBUA4j4J7GCR0OBjqFurP
'@thumb+ 0iUHbyfkPJv3jr19p1S8tzRu37jAtiOJjL0amnQcETUlWXpuOC4oKfDuq4rSvnpODngGo3R71JdUP8tM9hhhpTz5AL32/avoPO7dfv/NGAOC3l2HMV00bjFcfjY0qforNyr2nnMMW2tFFfdHT0pgFTp6j4iJ/2y0
'@thumb+ 5r1UYTjQr+IuVYg6jeN91OhE6Jo9Sq4jA9GFWDg0YBt7ilxC7Nn9dAdaHW8WvHLr3pN9I3CkDhUSk2hHfTIJhHOi9CAh+Toid00vrezIKqdvv6owv/mKbL6E2xYwnvFYP5FqNj3FJeuJlcT1pMI7h9PW/9SszA4a
'@thumb+ uX2n9ZzBW4C7F5sA7Qi+9NDWsCrVMQnW8Xi4NGU0T2477Cxn22z9DAbu4xqH3tOP312ncFuDI2OFculR7kM8GtjQvuIlH3+9ozzH4c4KRYjeHO17CniT3Jp+W1IZUTQfcb7ZJkV7QA1t2o8M9SFTWj4ODdkxNDvo
'@thumb+ 9Ht1oHedATsyauW9PqG+5mDp/AJuuQV/vEKGrH8/hpMK8ms73QQ3/gSTrMvX796erBszRhPjrZ1jpgOiupBW/OwKv2EToNr83TK5ON047CN1LzrQN+3M71VDY32q+QP+pb6qMm2q8pwCI8o+BBTczwWUjPrKZTas
'@thumb+ Fzdidd2oEpZ3Z67D2vs9Y3K/oonZ4t/nvQ17alhISEhISEhISEhIQbj4YLsY0KpxhohYXQUrLZZbTdu8wGLAnQnu/ap90Ed9CDChcA4W+o1UvN3CuJI9l8z71K4XcRcScnUZLqtYCFGEJQR2v1pStANt99hIo/dG
'@thumb+ uWg2gjqsemzo8cl5r1B+fC+0/pMHX6j6QmMlCpk3bZenz5N2PgnvlK102pRSLMlW07b3pJxQn+bthxSic4V49URY775c+yRISaOr9xAjqArbrF2ivWuoHDUegC/mecOp8hl5Nz0D6zmHxKkyIGdzub8Jl06XPoBt
'@thumb+ /aNs50FSB00nAiPr9fzK8JLIKVst1EgYHHhvLt30yu8GPyu1c0pj4EVO+26NLHmVz3iyyKvC1UOjoLO92QlBhDIvR15Ar3BC4AbraPACge9K7l3gHgVI8/4cSwfnOANoOjlXECviihmdH3AhWAzzyS9vtiVsGqb3
'@thumb+ ZKfw1bBEDcLcW4c1egAjiA35RifWidEaYIbrvR5702gtYk7YY54/DVqfERDl1pSDZf4Ig0zsLrDeLQvG7ZwxEZUhMIHCyL2rooZn1CDjgml/sAXfLeifwMg3OPT44Pf0fKdcnmCq81ckFVhCCCqQA0+ws3EWG+8D
'@thumb+ z163Ni1iXYQRjgj1IyI2R3tB4IVIDJ8aHTdFn/VEwzbnARAp+GTk2MPMv3PMQ04wYWIXABmKlbrP5EBDPMBED0dyticNBORDDDbIcMwO5srsff0j4RwQjeIWO0JwqVc8Lvoz4SEbzh9PW/l3JD+N6OA6lz2Xz3YV
'@thumb+ 9CJCI0hNYK7gLqQypVPVzAJ9PUyQ2imbGtqUhrWqzBfMt9pkG763IhRgdjtP/Kg3ZeUdf/aTLMna4EZ4t9Yq1uZa81rgB6k3WcFlC+ntW1lpCAfZnLpSNibihcATimXSP00+Xe9IaI0MF4PeMsKJbWAbyFnmZEz4
'@thumb+ oZO2gS0Ma738XcMKxYiE1NDP+MXuIbgmK1brjdJysEYNzbzoiPcXCWVMUCmihM+H2m5HqgSgBmcmLkN7RA6KLiqh8pGxz4SylsKGoKwPDThOhquJ287310+g1EPEAfnBofCW0ne5TQDM+MygIn1UO/so3cQc05Oa
'@thumb+ D6PLVYc76PqO6EZQ+HNgdfnhwfeUoMT9bbQsxYgNXghgiifYb+mM9ZjL/OZ9blSjhM1rLz1yOhCpB0vjehCZB0vhnUP8ETZeebjgH0t8J9QKnCXvrXM3FU4ALw/fs0h4VHdOabCxA9iDgbrAvq7bU2O6U/ROp2Ft
'@thumb+ Iz9MnWRTJaAJgOVIDMTIlTw/gMjA3W51e+uIl3CrYlUA0FKgBoIL/nh3AGXEc5QXzBFDp8nKFOQxsTTucznIKMVt4xT0SIr/JxBioANWroe8Pr/EUWtPU4ZysUM1bwnd0FaDnE5UAF0KCOed/GDr/zGY641traE0
'@thumb+ MRRnmX5GJEeMqtCohPrkzNfOazmY9oFsQpg6vEpc44xLGjYobOJ1eKc5tu+fLvLHSyAOorUh0NvOdaqV/o+Zb+4oVrac0CXwcwmc7uu+gDv0jFHgRlgYJRB52XyOe9XXnH2tOe69pBx/Ew/ezjY6rUNhkq40HFC8
'@thumb+ Dil0cLtCgbAKf86+rE4Er9H7Q5b9uFVUzsAAAAAElFTkSuQmCC
