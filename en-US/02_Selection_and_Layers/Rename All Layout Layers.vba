'@id rename-all-layout-layers

'@name Rename All Layout Layers
'@desc Rename all layers (including nested groups) across all master slide layouts in the active presentation sequentially by English shape type.
'@author ShibaVBA
'@icon mso:SelectionPane

Option Explicit

Public Sub RenameAllLayoutLayers()

    Dim dsn As Design
    Dim cl As CustomLayout
    Dim shp As Shape
    Dim counts As Object
    Dim total As Long

    On Error GoTo ErrHandler

    If Application.Presentations.Count = 0 Then
        MsgBox "Please open a PPT file first.", vbExclamation, "Notice"
        Exit Sub
    End If

    Application.StartNewUndoEntry

    For Each dsn In ActivePresentation.Designs

        For Each cl In dsn.SlideMaster.CustomLayouts

            Set counts = CreateObject("Scripting.Dictionary")

            For Each shp In cl.Shapes
                RenameLayoutShape shp, counts, total
            Next shp

        Next cl

    Next dsn

    MsgBox "Done!" & vbCrLf & _
           "Processed all layout layers: " & total, vbInformation
    Exit Sub

ErrHandler:
    MsgBox "Processing failed: " & Err.Description, vbExclamation

End Sub


Private Sub RenameLayoutShape( _
    ByVal shp As Shape, _
    ByVal counts As Object, _
    ByRef total As Long)

    Dim typeName As String
    Dim i As Long
    Dim child As Shape

    typeName = GetShapeTypeName(shp)

    ' Rename current object
    RenameObject shp, typeName, counts, total

    ' Recursively process nested groups
    If shp.Type = msoGroup Then

        For i = 1 To shp.GroupItems.Count

            Set child = shp.GroupItems(i)

            RenameLayoutShape child, counts, total

            Set child = Nothing

        Next i

    End If

End Sub


Private Sub RenameObject( _
    ByVal shp As Shape, _
    ByVal typeName As String, _
    ByVal counts As Object, _
    ByRef total As Long)

    If Not counts.Exists(typeName) Then
        counts.Add typeName, 0
    End If

    counts(typeName) = counts(typeName) + 1

    shp.Name = typeName & " " & counts(typeName)

    total = total + 1

End Sub


Private Function GetShapeTypeName(ByVal shp As Shape) As String

    Select Case shp.Type

        Case msoGroup
            GetShapeTypeName = "Group"

        Case msoTextBox
            GetShapeTypeName = "TextBox"

        Case msoPicture, msoLinkedPicture
            GetShapeTypeName = "Picture"

        Case msoAutoShape
            GetShapeTypeName = "Shape"

        Case msoLine
            GetShapeTypeName = "Line"

        Case msoTable
            GetShapeTypeName = "Table"

        Case msoChart
            GetShapeTypeName = "Chart"

        Case msoSmartArt
            GetShapeTypeName = "SmartArt"

        Case msoMedia
            GetShapeTypeName = "Media"

        Case Else
            GetShapeTypeName = "Object"

    End Select

End Function
