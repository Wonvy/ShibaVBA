'@id annotate-width
'@name Annotate Width
'@desc Annotates the width of each selected shape in centimeters with dimension lines.
'@author Xiaowan Briefing
'@icon mso:SizeToControlWidth

Option Explicit
Option Base 0

Sub bt_Mark_Width()
    On Error GoTo hexit
    Dim oSld As slide, oShp As shape
    Dim sText_A As shape, sText_B As shape
    Dim sLine_A1 As shape, sLine_A2 As shape
    Dim sLine_B1 As shape, sLine_B2 As shape
    Dim oOffset As Double
    oOffset = 14
    If ActiveWindow.Selection.Type = ppSelectionNone Then Exit Sub
    Set oSld = ActiveWindow.Selection.SlideRange(1)
    For Each oShp In ActiveWindow.Selection.ShapeRange
        With oShp
            Set sText_A = oSld.Shapes.AddTextbox(msoTextOrientationHorizontal, .left, .top - oOffset - 8, .width, 16)
            ShapeText_Set sText_A
            With sText_A
                .TextFrame.TextRange.Text = ConvertPointToCm(oShp.width) & " cm"
                .left = oShp.left + oShp.width / 2 - .width / 2
            End With
            Set sLine_A1 = oSld.Shapes.AddLine(.left, sText_A.top + sText_A.height / 2, _
                .left + .width, sText_A.top + sText_A.height / 2)
            LineStyle_Set sLine_A1, 2
            sLine_A1.ConnectorFormat.BeginConnect sText_A, 4
            Set sLine_A2 = oSld.Shapes.AddLine(.left, sText_A.top + sText_A.height / 2, _
                .left + .width, sText_A.top + sText_A.height / 2)
            LineStyle_Set sLine_A2, 1
            sLine_A2.ConnectorFormat.EndConnect sText_A, 2
        End With
    Next
    Exit Sub
hexit:     WriteLog "bt_Mark_Width", Err.Number, Err.Description
End Sub

Function ShapeText_Set(oShp As shape)
    On Error GoTo hexit
    With oShp
        oShp.line.Visible = msoFalse
        With .TextFrame.TextRange
            .Text = "cm"
            .Font.size = 12
            .Font.Color.RGB = RGB(255, 0, 0)
            .Font.name = "Microsoft YaHei"
            .Font.NameFarEast = "Microsoft YaHei"
        End With
        With .TextFrame
            .MarginBottom = 0
            .MarginTop = 0
            .MarginRight = 4
            .MarginLeft = 4
            .AutoSize = ppAutoSizeShapeToFitText    ' 根据文字调整形状大小
            .WordWrap = msoFalse   ' 形状中的文字自动换行
        End With
        With .TextFrame.TextRange.ParagraphFormat
            .LineRuleWithin = msoTrue
            .SpaceWithin = 1
            .LineRuleBefore = msoFalse
            .SpaceBefore = 0
            .LineRuleAfter = msoFalse
            .SpaceAfter = 0
            .Alignment = ppAlignCenter
        End With
    End With
    Exit Function
hexit:     WriteLog "ShapeText_Set", Err.Number, Err.Description
End Function

Public Function ConvertPointToCm(ByVal pnt As Double) As Double
    ConvertPointToCm = Round(pnt * 0.03527778, 2)
End Function

Function LineStyle_Set(oShp As shape, oType As Integer)
    On Error GoTo hexit
    With oShp
        .line.Visible = msoTrue
        .line.foreColor.RGB = RGB(255, 0, 0)
        .line.Weight = 1.5
        
        Select Case oType
            Case 0 ' 无箭头
                .line.BeginArrowheadStyle = msoArrowheadNone
                .line.BeginArrowheadWidth = msoArrowheadWidthMedium
                .line.EndArrowheadStyle = msoArrowheadNone
                .line.EndArrowheadWidth = msoArrowheadWidthMedium
            Case 1 ' <——
                .line.BeginArrowheadStyle = msoArrowheadTriangle
                .line.BeginArrowheadWidth = msoArrowheadWidthMedium
                .line.EndArrowheadStyle = msoArrowheadNone
                .line.EndArrowheadWidth = msoArrowheadWidthMedium
            Case 2  ' ——>
                .line.BeginArrowheadStyle = msoArrowheadNone
                .line.BeginArrowheadWidth = msoArrowheadWidthMedium
                .line.EndArrowheadStyle = msoArrowheadTriangle
                .line.EndArrowheadWidth = msoArrowheadWidthMedium
            Case 3  ' <——>
                .line.BeginArrowheadStyle = msoArrowheadTriangle
                .line.BeginArrowheadWidth = msoArrowheadWidthMedium
                .line.EndArrowheadStyle = msoArrowheadTriangle
                .line.EndArrowheadWidth = msoArrowheadWidthMedium
            Case 4  ' <—— ·
                .line.BeginArrowheadStyle = msoArrowheadTriangle
                .line.BeginArrowheadWidth = msoArrowheadWidthMedium
                .line.EndArrowheadStyle = msoArrowheadOval
                .line.EndArrowheadWidth = msoArrowheadWidthMedium
            Case 5  ' · ——>
                .line.BeginArrowheadStyle = msoArrowheadOval
                .line.BeginArrowheadWidth = msoArrowheadWidthMedium
                .line.EndArrowheadStyle = msoArrowheadTriangle
                .line.EndArrowheadWidth = msoArrowheadWidthMedium
            Case Else ' ——
                .line.BeginArrowheadStyle = msoArrowheadTriangle
                .line.BeginArrowheadWidth = msoArrowheadWidthMedium
                .line.EndArrowheadStyle = msoArrowheadTriangle
                .line.EndArrowheadWidth = msoArrowheadWidthMedium
        End Select
        
    End With
    Exit Function
hexit:     WriteLog "LineStyle_Set", Err.Number, Err.Description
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
