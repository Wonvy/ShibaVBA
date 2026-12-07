'@id straighten-vertices
'@name Straighten Vertices
'@desc Align and straighten the vertices of selected freeform shapes.
'@author Xiaowan Briefing
'@icon mso:InkCovertToGeometry

Option Explicit
Option Base 0

Sub bt_Attention()
    On Error GoTo hexit
    Dim oShp As shape
    Dim i As Integer
    Dim pointsArray() As Integer
    If ActiveWindow.Selection.Type = ppSelectionShapes Then
        For Each oShp In ActiveWindow.Selection.ShapeRange
            If oShp.Type <> 5 Then Exit Sub
            With oShp
                If .Nodes.count > 50 Then
                    If MsgBox("Vertex count exceeds 50, which may cause PowerPoint to freeze. Continue?", vbYesNo) = vbNo Then Exit Sub
                End If
                ReDim pointsArray(.Nodes.count, 2)
                
                For i = 1 To .Nodes.count
                    With .Nodes(i)
                        pointsArray(i, 1) = .Points(1, 1)
                        pointsArray(i, 2) = .Points(1, 2)
                    End With
                Next
                .Rotation = 0
                For i = 1 To .Nodes.count
                    .Nodes.SetPosition i, pointsArray(i, 1), pointsArray(i, 2)
                Next
                Erase pointsArray
            End With
        Next
    End If
    Exit Sub
hexit:     WriteLog "bt_Attention", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAQ0SURBVFhHYxiywNTUlBdIsU
'@thumb+ J4dAa5ubkG9fX1V2tqanakpaUJQ4XpA/Lz8/WBlj/s7e3939nZ+R/oGDuoFO0B1OcPu7q6/re3t/+vqqrqTk1NZYFKUx0w2aVPUPFq3GnG4H6LrTA7WwfZ8srKyh6oOuoC28ypMp4169s86zbu9qhef9yldvuciP
'@thumb+ SqgMaGulsQy9v+11eW1kOVUxe4Va6J9KzZcMm9cs0cj8qVdiYxbUKpqQmGjQ21d0CWt7W1/q+obZzqVL8nWKZuHztUG3WAZ9XaWK+6LbecixfbQ4UY/jMwMDbU1lzr7e0DB3tNVVUHg+EMFveqjcs9qtbOhCqjDn
'@thumb+ CvWOPsWrJEH8plcC5ZaOFVv627tr65sr2t5Ut1dfUEqBSDjnemgGf1xrPuFessoELUBc5Fywx8mnY8Cp147r9Xw/ZlRUV51kBhJogsBLhXru5zLVtWAeVSD9im9kl41W+5G9x74n9Q95H/HjUbJkGlUIB71do2l+
'@thumb+ IljVAu9YBH1bqO8CmX/gd1gSxfjzWr2cbVsXvXbz7uUrTUDSpEHWCbM0sBGLST/Nr2HXItXhwMFUYBFhndot51mzcDs+gCqBB1gEZIHSsw6A+6Vawuditf2epWuS7FqXCBg1PebF3n7Bk6zoWL3D1rNrZ51W0+61
'@thumb+ m7YaqcuzsbVCv1gGf9OlWP+m3SbuWrYoGOme9euXarW/nqXe4Vq3e6V63bAsQTXcpWmEOV0wdImQdzgDCUOwoGNwBWzWaTJk2q7O/vL8OFJ0+eXFFbW5sKVI5SsKEAy6RuL++GrSscC+aCygFGkJiGfQi3Q97cTm
'@thumb+ BNuda9YtUii+ReU5A4Muju7q7/TwTYv3//a6By3LkIaFFp9Kxb/71qN30EcuG1nkP+PDefpu3fomZc/w904BPL1AkmUCkwAPkQagdecOLEidtA5bgd4Jg/LzCw89B///b9f9wqV6dAhcHAJKpe0ath66WQvpP/vR
'@thumb+ u3oTiCWAccP34cvwOcKxYKeTdsuw+yBORjYKk3zTF3TrFDzuxSx9zZGa6lS1f6t+4B1xWgkLBNnw6ODqo5AAQ8q9Z5+DTvfBfaf/p/GLBWDJt4Fo5BFvs2bgfj4J7j/z1rN79i0MkUmDapPxdqB15AlANAwCZ5gq
'@thumb+ 5H9dppwIR3ARgKd4D0baDDrgPTxi3fph3//YChENh1+L9r2YqpDBp1rJMmTSiC2oEXEO0AJADKMiANzEDM6la6YnZQ52FwSLiWLOsHKQCBvr6+cqgdeAE5DoAD9+p1U4J7jwMtP/rfuXhpH1QYDKiaBtCBjG0cu3
'@thumb+ PR4kkB7fv/+7bs+uNSshTeRIMBYCFUDbUDLzh16tQToHLSHACqfi0SOg0tEtp1DMNrNKDCKADYbkwDGn4XlM9BvsSGz549e2fRokV7gcpp0q8EpRVQwQXyHT48MJ1aTMDAAACrrzS4CsTTkgAAAABJRU5ErkJggg
'@thumb+ ==
