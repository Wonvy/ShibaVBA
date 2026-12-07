'@id rename-layers-to-english

'@name Rename All Layers to English
'@desc Rename all layers (including nested groups) on the selected slides using numbered English type names. [Note] Rebuilding groups will lose animations.
'@author ShibaVBA
'@icon mso:SelectionPane

Option Explicit

Private NameCounts As Object

Public Sub RenameSelectedSlidesLayers()

    Dim sld As Slide
    Dim shp As Shape
    Dim topIDs() As Long
    Dim i As Long, n As Long

    If Application.Presentations.Count = 0 Or ActiveWindow Is Nothing Then Exit Sub

    If ActiveWindow.Selection.Type <> ppSelectionSlides Then
        MsgBox "Please select the slides to process in the thumbnail pane first.", vbInformation, "Notice"
        Exit Sub
    End If

    If MsgBox("This operation will ungroup and regroup objects to rename inner layers, which will lose animations on grouped objects. Do you want to continue?", _
              vbYesNo + vbQuestion, "Confirm Operation") <> vbYes Then
        Exit Sub
    End If

    On Error GoTo ErrorHandler

    Application.StartNewUndoEntry

    Set NameCounts = CreateObject("Scripting.Dictionary")

    For Each sld In ActiveWindow.Selection.SlideRange

        ' Save original top-level shape IDs
        n = sld.Shapes.Count
        If n > 0 Then
            ReDim topIDs(1 To n)

            For i = 1 To n
                topIDs(i) = sld.Shapes(i).Id
            Next i

            ' Process each original shape
            For i = 1 To n

                Set shp = FindShapeById(sld, topIDs(i))

                If Not shp Is Nothing Then

                    If shp.Type = msoGroup Then
                        Call RebuildGroup(sld, shp)
                    Else
                        shp.Name = NextName(GetTypeName(shp))
                    End If

                End If

                Set shp = Nothing

            Next i
        End If

    Next sld

    MsgBox "All layer names updated successfully!"
    Exit Sub

ErrorHandler:
    MsgBox "Error " & Err.Number & vbCrLf & _
           Err.Description & vbCrLf & _
           "Please restore your backup if necessary.", _
           vbExclamation

End Sub

' Rebuild nested groups from the inside out
Private Function RebuildGroup( _
    ByVal sld As Slide, _
    ByVal grp As Shape) As Long

    Dim children As ShapeRange
    Dim child As Shape
    Dim newGroup As Shape
    Dim childIDs() As Long
    Dim indices() As Long
    Dim i As Long, idx As Long

    ' Temporarily ungroup current group
    Set children = grp.Ungroup

    ReDim childIDs(1 To children.Count)

    For i = 1 To children.Count

        Set child = children(i)

        If child.Type = msoGroup Then

            ' Rebuild nested group first
            childIDs(i) = RebuildGroup(sld, child)

        Else

            ' Rename normal objects
            child.Name = NextName(GetTypeName(child))
            childIDs(i) = child.Id

        End If

        Set child = Nothing

    Next i

    ' Find rebuilt objects by their IDs
    ReDim indices(1 To UBound(childIDs))

    For i = 1 To UBound(childIDs)

        idx = FindShapeIndexById(sld, childIDs(i))

        If idx = 0 Then
            Err.Raise vbObjectError + 100, , _
                "Cannot find shape ID: " & childIDs(i)
        End If

        indices(i) = idx

    Next i

    ' Regroup objects with original hierarchy
    Set newGroup = sld.Shapes.Range(indices).Group

    ' Rename group itself
    newGroup.Name = NextName("Group")

    RebuildGroup = newGroup.Id

End Function

' Get English object type
Private Function GetTypeName(ByVal shp As Shape) As String

    Select Case shp.Type

        Case msoTextBox
            GetTypeName = "TextBox"

        Case msoPicture, msoLinkedPicture
            GetTypeName = "Picture"

        Case msoAutoShape
            GetTypeName = "Shape"

        Case msoTable
            GetTypeName = "Table"

        Case msoChart
            GetTypeName = "Chart"

        Case msoSmartArt
            GetTypeName = "SmartArt"

        Case msoLine
            GetTypeName = "Line"

        Case msoMedia
            GetTypeName = "Media"

        Case Else
            GetTypeName = "Object"

    End Select

End Function

' Generate sequential names
Private Function NextName(ByVal typeName As String) As String

    If Not NameCounts.Exists(typeName) Then
        NameCounts.Add typeName, 0
    End If

    NameCounts(typeName) = NameCounts(typeName) + 1

    NextName = typeName & " " & NameCounts(typeName)

End Function

' Find shape by ID
Private Function FindShapeById( _
    ByVal sld As Slide, _
    ByVal targetID As Long) As Shape

    Dim shp As Shape

    For Each shp In sld.Shapes

        If shp.Id = targetID Then
            Set FindShapeById = shp
            Exit Function
        End If

    Next shp

End Function

' Find shape index by ID
Private Function FindShapeIndexById( _
    ByVal sld As Slide, _
    ByVal targetID As Long) As Long

    Dim i As Long

    For i = 1 To sld.Shapes.Count

        If sld.Shapes(i).Id = targetID Then
            FindShapeIndexById = i
            Exit Function
        End If

    Next i

End Function
