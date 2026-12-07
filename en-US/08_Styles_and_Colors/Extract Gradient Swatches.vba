'@id extract-gradient-swatches
'@name Extract Gradient Swatches
'@desc Extract color swatches from the gradient fill of the selected shape.
'@author Xiaowan Briefing
'@icon mso:ViewPredecessorsSuccessorsShow

Option Explicit
Option Base 0

Sub bt_GradientSolid()
    On Error GoTo hexit
    Dim oShp As shape
    Dim sWidth As Long
    Dim sHeight As Long
    Dim aShp As shape
    Dim colorshp As shape
    Dim oGdiStop As GradientStop
    
    If ActiveWindow.Selection.Type = ppSelectionNone Then Exit Sub
    For Each oShp In ActiveWindow.Selection.ShapeRange
        With oShp
            If F_HasGradient(oShp) Then
                For Each oGdiStop In oShp.Fill.GradientStops
                    With ActiveWindow.Selection.SlideRange.Shapes.AddShape( _
                            msoShapeRectangle, _
                            oShp.left + oShp.width * oGdiStop.Position, _
                            oShp.top - 30, _
                            20, _
                            20)
                        With .line
                            .Visible = msoTrue
                            .Weight = 1
                            .foreColor.RGB = RGB(90, 90, 90)
                        End With
                        With .Fill
                            .Solid
                            .foreColor.RGB = oGdiStop.Color.RGB
                        End With
                    End With
                Next
                '                        oShp.Fill.GradientAngle = 0
            End If
        End With
    Next
    Exit Sub
hexit: WriteLog "bt_GradientSolid", Err.Number, Err.Description
End Sub

Public Function F_HasGradient(shp As shape) As Boolean
    Dim GradientStopCount As Long
    On Error Resume Next
    GradientStopCount = shp.Fill.GradientStops.count
    On Error GoTo 0
    If GradientStopCount <> 0 Then
        F_HasGradient = True
    Else
        F_HasGradient = False
    End If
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAITSURBVFhHYxgFo2AUjAIY2J
'@thumb+ BtaLwt18Rnc56xJzoGia/NMDKHKqU+mB6nJ3W33enD52le/99MdMfAn6d6/r/b7vh9bqKOIlQLdcH0BE2Vh13Ov99N8vz/st8dA7+b5PH/UbfL/0UZetpQLdQFs2M0lYEO+PFmosf/531uGBgUCve7nP8uS9HXgm
'@thumb+ qhLpgVo6vwpMf1/7+5vv9/zPDGwP/m+AJDwu3/iWgGaagW6oJ6W1vmoxU2maeqbbpPVNq0o+PTNTZdp6uss90ye/wdCxaWO+TOKkPHjnlzyx1yZucaR/YIQ42lPnCvWnctbNL5/0HdRzBwcM+x/yH9p/7bZ08Lhy
'@thumb+ qnOmD0qFpzNbDz0H/fph1Y8M7/QV2H/9vnzIiGqqc6ADngemDnYbBl2HBQ15H/jlkzY6DqqQ88KtecC51w5j8oFNAxyPKg7qP/1TOWukGVUx/Ypk42dC5YFOWYPSMSHTsUzImyzZrlt73CJeJOm9OSy432Sy41oG
'@thumb+ KQ2I0Wx8W7i8ytoUZSH1xttF35f0ng/x8zgVkYDf8E4v+LA/6fqrLugSqnPrhUb7cUZBm2Ag2EQeXKyQrrDqhy6oNLDQ6r/gILLvT6BIZBhdoJWobA+Xrb7reT3P886HL5Ayy+UTBI7PUEt99HK63zoMqpD6aEaH
'@thumb+ CD6owFQLw4XV8TGYPE5ybqa050l2ODKh8Fo2AUjHjAwAAASUCcFxVijEgAAAAASUVORK5CYII=
