'@id split-animation
'@name Split Animation
'@desc Splits visible shapes on the current slide onto separate duplicated slides for step-by-step animation.
'@author Xiaowan Briefing
'@icon mso:AnimationPreviewMenu

Option Explicit
Option Base 0

Sub bt_LayerToSlide()
    On Error GoTo hexit
    Dim oSld As slide
    Dim oSldNew As slide
    Dim oShp As shape
    Dim i, o, oCount As Integer
    Dim pptLayout As CustomLayout
    Dim oSlideindex As Integer
    Dim oShpID As Integer
    If ActiveWindow.Selection.Type = ppSelectionNone Then Exit Sub
    
    Set oSld = ActiveWindow.Selection.SlideRange(1)
    Set pptLayout = ActiveWindow.Selection.SlideRange(1).CustomLayout
    oSlideindex = ActiveWindow.Selection.SlideRange(1).slideIndex
    ActiveWindow.Selection.Unselect
    oCount = oSld.Shapes.count
    For i = 1 To oCount Step 1
        If oSld.Shapes(i).Visible = msoTrue Then
            oShpID = oSld.Shapes(i).ID
            With oSld.Duplicate
                For o = .Shapes.count To 1 Step -1
                    If .Shapes(o).ID = oShpID Then
                    Else
                        .Shapes(o).Delete
                    End If
                Next
            End With
        End If
    Next
hexit:
End Sub

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAATCSURBVFhH7ZZ/TFtVFMfrNC
'@thumb+ b+Y+Ki0yUbib/3nxnqn4VsrW2hLaWwueg0uk1NlilDK0hfgZaug1YGJcNtiVNGKXWUAi22UMqPrQM2KDD52UqUDNwC22BTnNHNoDme+7hAhZYxHP3LT/JN++6975zz7j3nvMf5n/9CzP5jW/gpps30MvLEMY4Tok
'@thumb+ wHQy8jy1aJ+hGxpu6qONvZTocii0Bp5csNrSDNabi97eBXL9DhyBGf5SxOOnIBklFCpiqDDkeGre/rHxVrXJcT885C0uetIFY7O+hUZBCkWWRyvRekhzyQoGvE36YZQbrlVTq99oiyakuT8s+DVNvAihxDnMpuoN
'@thumb+ Nry0vJyscx+ycTc8/MByDXnwOsBj+Hy32QLls7RIxtD5v9Ws98AAl4FLLcFuClmhJwyTqqe0AuXydIs+6Jy7RbhUz1KcFnFRZsMDax1l0r0dS7US1iTX0bPvkFaY57MkHXPO98TrLDzSDJcV/Htd24zidW153He7
'@thumb+ z4v0mSU18v1rhr47JqHSJltXu7omwX9bwAL6PqaYmmzrWruB92GrshKb8dM5yoDeQGolZWxJFU614SABmTHW5hj0NuIJpdT+4ner3oIuwo7IL4bNdxXkbNeup2KRhhKj7hbeJ0qZPViU3YQ43X0HYydbM8PIU5Fs
'@thumb+ 94mGQ3KbVQRlciUqLJRzowRxrbYvaf3ELNr4ztKUUb8PyqSPThtz28SJOS5XkhTuMu5HCAWl0FQpVDJdU1zbBll3P3INhkzPUCP8sz8vK7RQfQxGOoJ1APEXurQpheIcBuN05KLZTTOcnwqV/LbphKzvzGbap01Q
'@thumb+ wP9Z4N+P3TQ0NDv/b09FysqanR83i856nZeyM+2/l9Imm/IRwTkS3nqVxjTKG56sroD6MQBr/fP2U0Gt+mZlcGP80SI8Pax2QK6ZxsOz+rYZIpKKu89fP134ijgSuXwObzwszff7GOg5mYmICCgoI3qPm7I1TZ1U
'@thumb+ n5WBGLHJMsJxLrzoCcMbvGx0Z+oj6gcyQAe7/Uw/EmO0zdmqajCwwODk4JBIJN1MWyPEC+euT42g12Pvc2lGFybmOcN0ornXZqm6X70jB8ZCqCD1Hq6hIYxB1ZjNls1lIf4Yn94OiL2GLvJLClSPr+bG2j8xEh44
'@thumb+ jnK207Yz+2VPT29vZRuyxzAaSfPgGp5qPwSXkxeAa66OwsXQh1Ex6B0vYeacnEOUlCub4VJBp3GTfV/BRdwtm48ZlN/kCAPfs5ggMg+tRyDA6cKoSvvXXwx5932DVYHTepifDg9leQjkgk0TZcEzL2d+hUMBtIqb
'@thumb+ FWKYsDUJAASo1QEhTAwMDADXp/aF55K3c9bv/NHcYufNN5vo1JKXmOTi3mYazz71irlOAADuIRKCxfQNNgN52dxefzLf8pJ1Jad0t1zTMilV1Bh8Jis9kM1C4LCYAkIHlqnaMMAuNjdGYBk8mUSW8PjSCt4k2e4n
'@thumb+ QsvVwWqVT6bCAQ+IXaho4f/bDvpAFKztXB9O//Sg+Wvr6+cS6XO59H9wVsLrtJkyEMX70Mnn4f+38xo6OjMzqdjnw93X9IENhkZqMIQX9//1heXl4iXb42REdHb7ZarWpMsk5SaqTrdXZ2tpeXl6uioqKepMsQDu
'@thumb+ cfR6qwSNZt5tcAAAAASUVORK5CYII=
