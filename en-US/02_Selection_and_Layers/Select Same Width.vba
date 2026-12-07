'@id select-same-width
'@name Select Same Width
'@desc Select all shapes on the current slide that have the same width as the selected shape.
'@author Xiaowan Briefing
'@icon mso:ControlPropertyWidthValue

Option Explicit
Option Base 0

Public Sub bt_SameWidth()
    On Error GoTo hexit
    Dim oSld As Object
    Dim oShp As shape
    Dim sWidth As Long
    Dim sHeight As Long
    
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then Exit Sub
    If ActiveWindow.Selection.ShapeRange.count > 1 Then Exit Sub
    
    Set oSld = ActiveWindow.View.slide
    
    With ActiveWindow.Selection.ShapeRange(1)
        sWidth = Round(.width)
        sHeight = Round(.height)
    End With
    
    ActiveWindow.Selection.Unselect
    For Each oShp In oSld.Shapes
        With oShp
            If sWidth = Round(.width) And .Visible = msoTrue Then
                .Select msoFalse
            End If
        End With
    Next
    Exit Sub
hexit:     WriteLog "bt_SameWidth", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAARuSURBVFhHYxgUwNDQkEVHR0
'@thumb+ dRRkZGSUREhKYYCJS1tLRkoVZDAMjyDRs2fLh06dL3Cxcu0BRfvnz5x8qVK68CrWWD2A4E0tLSylevXv3zn07g9OnT94HWIhwACnqQ66DyNAfHjx+/DbR21AGjDkA4AJQLbty4AZWmPTh58uRzoLUIB2hoaEjMmD
'@thumb+ Fj/RYg2LRp02ZaYqAVWydPnjwbaC0LxHYgCAsL0zY2NraHcmkOgCWhY2BgoCiUy8AQFBSkGBERYQbl0hx4eHiYe3t7C0C5DAyurq6ivr6+ylAuzYGdnZ0K0E4uKJeBAeh747i4uGAol+bAz88vBBgFElAuA4Ozsz
'@thumb+ Ofra0tQoDGAFj7Sri7uyNyQVRUlFFMTEwQlEtzAIz/YJQQAHECAgI0oFyaAxcXFw17e3tuKBecC+RCQ0ONoFyaA2AIGIGiHcqFlAPAKHCHcmkOfHx8PFDKAWC24HdycpKCcpEBo5SUFIecey4iwQDFcGAmKA0G5s
'@thumb+ EFHEAKpA8kjgIsLCykgImeHcoFZ0MzYDaMgHIZXEpX+nrWbjzv3bD1lkvpssM6IaVqIHFgaSmzePHic4cPH76yf//+y8j4yJEjV+bOnbsNqAxcxJrENFu6V64+79Ow7YZH9frjTmVLTUHiIAAMgUgvLy+Eh4HxIQ
'@thumb+ QUBDcU3SpWe/s27/ocPuXCf9+mnd+dixZ6gxUBAajSun79OrRKwQTASuYpUBk8tFxKlqQEdBz4Hz7p/H+fph1PnIsXm4DEHR0d5czNzUEhBAGRQUHq0e5Gho7VWx39mnd/Du459h/o+7vGETUGUCVgIMjAIAWstn
'@thumb+ 9A7cMAx44fvwNVCgeWSX1eQA+9DO45DnaETeVGXW9zDSOgh4WhSoAOiPQW8M6fnO/bsvtdINDF/m17/3vVrL/iWrp0pmvpsiWuZUBctW6JYUBu1Y0rl15D7cMAZ08dv6gb2lDgXr1+GVhP2fLFriVLZnnVbn7g37
'@thumb+ rnf2DXYaAjdj10Tm2NzEUuiBScy/k867c+Duk98d+3cft/n8Zt/4OAiiOmXobjqNl3/1sntu25fe3iY6h9GODimWMnzVKnHYid9xBFb0D7AbCZILPDJp7971G76QjUaiioqWF0r14TAwyBHwHt+/+DXOtZu+GmW+
'@thumb+ nyZa6lyzeDceW6zUaBBU3Xr156BbUPA5w7deKCbnhDFTAEtoL1lCzb5FyydAUwBJ6AQ6Dz4H/f5p1v3MpWukBtRgUuFasjfFv3/ICkgS239H0LtKBSYACsP2XOk5gGTGKbnX2atr8AmQlMC69dSpfaQaWwA9fKVe
'@thumb+ GgkAifDE657+zz58MbKoRywalTp54AlbFCVDMwOBUuCvdr3fMnbNI5UI4ibDkMuFSsjPCu23QDGG+PgZqOGIZXK4HEQX26VatWXQX2bO6AGpbI+OzZs3cWLVq0F6gM7ADjyBZTt4pVl70btj30qt10wbl8OcktLl
'@thumb+ CBwqbokcMLLdVgAJR6cWG473Wii7nULH15gEyQOEZpOEgAAwMAJ34MpzFe7LsAAAAASUVORK5CYII=
