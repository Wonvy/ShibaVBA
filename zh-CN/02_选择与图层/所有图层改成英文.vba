'@id rename-layers-to-english

'@name 所有图层改成英文
'@desc 将所选幻灯片的所有图层（含嵌套组合）重命名为英文类型编号 【注意】重建组合会丢失动画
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
        MsgBox "请先在缩略图窗格选择需要处理的幻灯片。", vbInformation, "提示"
        Exit Sub
    End If

    If MsgBox("此操作会拆组并重建组合以重命名内部图层，组合对象的动画将会丢失，是否继续？", _
              vbYesNo + vbQuestion, "确认操作") <> vbYes Then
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
