'@id vectorize-characters
'@name Vectorize Characters
'@desc Convert characters in selected text boxes into editable vector shapes.
'@author Xiaowan Briefing
'@icon mso:XDInsertPictureControl

Option Explicit
Option Base 0

Sub bt_CharacterOutline()
    On Error GoTo hexit
    Dim oShp1 As shape
    Dim oSld As Object
    Dim oRng As TextRange
    Dim wCount As Long
    Dim oRect As shape
    Dim oColor As Double
    Dim dOffset As Double
    Dim wname As String
    dOffset = 0
    
    Set oSld = ActiveWindow.View.slide
    
    For Each oShp1 In ActiveWindow.Selection.ShapeRange
        With oShp1
            wname = Get_Type(.Type, False) & "-" & .ID
            .name = wname
            
            .Visible = msoFalse
        End With
        
        With oShp1.TextFrame.TextRange
            
            For wCount = 1 To .Characters.count
                Set oRng = .Characters(wCount)
                With oRng
                    '添加色块
                    Set oRect = oSld.Shapes.AddShape(msoShapeRectangle, _
                        oRng.BoundLeft - dOffset, _
                        oRng.BoundTop - dOffset, _
                        oRng.BoundWidth + dOffset, _
                        oRng.BoundHeight + dOffset)
                    
                    With oRect
                        .name = "Vectorized" & "-" & wCount
                        .Tags.add "linshi", "1"
                        .Fill.Visible = msoTrue
                        .Fill.foreColor.RGB = oRng.Font.Color
                        .Fill.transparency = 0.8
                        .line.Visible = msoFalse
                    End With
                    
                    With oShp1.Duplicate
                        .name = "Vectorized" & "-" & wCount & "b"
                        .Visible = msoTrue
                        .left = oShp1.left
                        .top = oShp1.top
                        .TextFrame.TextRange.Font.Color.RGB = oRng.Font.Color
                    End With
                    
                End With
                
            Next
        End With
        bt_CharacterOutline_Bool wname
    Next
    Exit Sub
hexit:     WriteLog "bt_CharacterOutline", Err.Number, Err.Description
End Sub

Public Function Get_Type(ByVal ID As Integer, Optional ByVal En As Boolean = 1)
    Select Case ID
        Case 1
            If En Then
                Get_Type = "msoAutoShape"
            Else
                Get_Type = "AutoShape"
            End If
            
        Case 3
            If En Then
                Get_Type = "msoChart"
            Else
                Get_Type = "Chart"
            End If
            
            
        Case 5
            If En Then
                Get_Type = "msoFreeform"
            Else
                Get_Type = "Freeform"
            End If
            
        Case 6
            If En Then
                Get_Type = "msoGroup"
            Else
                Get_Type = "Group"
            End If
            
        Case 9
            If En Then
                Get_Type = "msoLine"
            Else
                Get_Type = "Line"
            End If
            
        Case 16
            If En Then
                Get_Type = "msoMedia"
            Else
                Get_Type = "Media"
            End If
            
        Case 12
            If En Then
                Get_Type = "msoOLEControlObject"
            Else
                Get_Type = "OLE Object"
            End If
            
        Case 13
            If En Then
                Get_Type = "msoPicture"
            Else
                Get_Type = "Picture"
            End If
            
        Case 14
            If En Then
                Get_Type = "msoPlaceholder"
            Else
                Get_Type = "Placeholder"
            End If
            
            
        Case 17
            If En Then
                Get_Type = "msoTextBox"
            Else
                Get_Type = "Text Box"
            End If
            
        Case 19
            If En Then
                Get_Type = "msoTable"
            Else
                Get_Type = "Table"
            End If
            
        Case 24
            Get_Type = "SmartArt"
            
        Case Else
            Get_Type = ID
            
    End Select
    
    '    Debug.Print "msoAutoShape" & "|常用图形1|" & msoAutoShape
    '    Debug.Print "msoCallout" & msoCallout
    '    Debug.Print "msoCanvas" & msoCanvas
    '    Debug.Print "msoChart" & "|图表3|" & msoChart
    '    Debug.Print "msoComment" & msoComment
    '
    '    Debug.Print "msoDiagram" & msoDiagram
    '    Debug.Print "msoEmbeddedOLEObject" & msoEmbeddedOLEObject
    '    Debug.Print "msoFormControl" & msoFormControl
    '    Debug.Print "msoFreeform" & "|自由曲线5|" & msoFreeform
    '    Debug.Print "msoGroup" & "|分组6|" & msoGroup
    '
    '    Debug.Print "msoLine" & "|直线9|" & msoLine
    '    Debug.Print "msoLinkedOLEObject" & msoLinkedOLEObject
    '    Debug.Print "msoLinkedPicture" & msoLinkedPicture
    '    Debug.Print "msoMedia" & "|视频16|" & msoMedia
    '    Debug.Print "msoOLEControlObject" & "|视频12|" & msoOLEControlObject
    '
    '    Debug.Print "msoPicture" & "|图片13|" & msoPicture
    '    Debug.Print "msoPlaceholder" & "|占位符14|" & msoPlaceholder
    '    Debug.Print "msoScriptAnchor" & msoScriptAnchor
    '    Debug.Print "msoShapeTypeMixed" & msoShapeTypeMixed
    '    Debug.Print "msoTable" & "|表格19|" & msoTable
    '
    '    Debug.Print "msoTextBox" & "|文本框17|" & msoTextBox
    '    Debug.Print "msoTextEffect" & msoTextEffect
    '    Debug.Print "|SmartArt24|"
End Function

Sub bt_CharacterOutline_Bool(bname As String)
    On Error GoTo hexit
    Dim cName As String
    Dim oSld As Object
    Dim Myarr3() As String
    Dim ShapeIndex As Integer
    Dim n As Integer
    
    n = 0
    
    Set oSld = ActiveWindow.View.slide
    For ShapeIndex = oSld.Shapes.count To 1 Step -1
        If oSld.Shapes(ShapeIndex).Tags("linshi") = "1" Then
            cName = oSld.Shapes(ShapeIndex).name
            oSld.Shapes(cName & "b").Tags.add "linshi", "1"
            Call 布尔运算(oSld, oSld.Shapes(cName & "b"), oSld.Shapes(ShapeIndex))
        End If
    Next
    
    For ShapeIndex = oSld.Shapes.count To 1 Step -1
        If oSld.Shapes(ShapeIndex).Tags("linshi") = "1" Then
            n = n + 1
            ReDim Preserve Myarr3(n)
            Myarr3(n - 1) = oSld.Shapes(ShapeIndex).name
            oSld.Shapes(ShapeIndex).Tags.Delete ("linshi")
        End If
    Next
    oSld.Shapes.Range(Myarr3).group.name = bname & "_Vector"
    Exit Sub
hexit:     WriteLog "bt_CharacterOutline_Bool", Err.Number, Err.Description
End Sub

Function 布尔运算(sld1 As slide, shape1 As shape, shape2 As shape)
    On Error GoTo hexit
    #If Mac Then
        shape1.Select msoTrue
        shape2.Select msoFalse
        CommandBars.ExecuteMso "ShapesIntersect"
    #Else
        sld1.Shapes.Range(Array(shape1.name, shape2.name)).MergeShapes (msoMergeIntersect)
    #End If
    Exit Function
hexit:     WriteLog "Boolean Operation", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAQjSURBVFhH1Zf/T1tVGMZv4q
'@thumb+ aL0Yh/gf4HmBgBmyZiZKtTajKbTQEJEhTRgSyQEMfazg0CGrvQtGPT8aO/SebqHGVhDAbtbXEiY+vYnIE5M2wDK2xlrgPb8vi+x9PCqHzbuD/4JE8azjk9z+e859xyj5KXl5ddXFxsLi0tNRuNxh2KhsrOzn6uoK
'@thumb+ Bgb0lJidlkMn1ATU8oFG6x2WxoaWlBeXl5j2hUlC0aeLNOp9vV2Ngosqqrq8epLUMhGovdbkdDQwPq6+vvNDU1DZJ/2Wg3Nzeft1qtoxaLRQDU1NT8KQC47BUVFV0c3tfXBy0VDAbhdDp59cNUeScBPEkWeowoB+
'@thumb+ U4TaWqKjIzM3fK3JQ2c5nkGE3l9XrBZ0HmprRlowDiszOIR8NIxO7Llgfl8Xig1+vflbkpPTrA/Dxmw9cwPXQMt9QvEbl6nECmZeeCNANIzM1QeBsmes2YOGchW3F3rEv2LkgzgHh0CpO+rwjAgsn+g5joqcedke
'@thumb+ 9k74K0q0BsFpFfXbTy/SKctyEaTH+wtDsDpPj927h7/SytvB3R0BDm4zHZsyBNAdai/y9AdC6G8fBfCEf++/leqx4KYCb6N466r8DU3IVPv1ExNHZL9ixoamYWP/82ias3byNBvwnLad0AHH7EPYL8A53YZunAVn
'@thumb+ MHPjniwfD1sBxB/2Sm7qGp/QJet7pRZDuLMxfGZU+61gWQDDcePI3t+93iM//AaWyzdmD3US8Cf0wjcm8OX1A4w23/vBMG+nzvUM+yEGsGeDC8U3wmLSAoqIq2w3slhNaOEbxJ4W+Qud9AlShmiOF0iDUBiHCaNF
'@thumb+ +E/7vypU5BfK2i91KQIC7T+MUQVAlbeiVWBYhEY3TgVg5Pmsdwyfcc86HvchCHTxEEnZUUhMUtILoXQawK0H0xSBO4Vw1PmivBq93TpgqIVoIwLobgStB2dMvtUOl9YEWAdvV3vLr3R7G6pWHLWUBwJdqoEgEJQe
'@thumb+ 1JiNf2nRKPLz+cA351ZYDv/TfEF9YDwE6eCbEdEiJ5Jrj9Q2c/EloCsJc7EzxfRatHAvhW3wJ93Q/YShMx+XrN38ulLfyYfqy66PDZXZeQRwDvt/QKAL/fj5f1r6QBKPzezgBnhoMoocEfETFTP4zLD/ej1H4Oth
'@thumb+ MXEbgxBcfJAPZ9K6bHwPlBvPCi7i0ZqyhZWVnPGwyGnXxpCIVCYhCTPqrj5KVvA4lEAsdPnMQO0y5bbm6ujuI3KYWFhZ/xdclsNotLg4/e2/mgbIT9PlU8djznTwM+uFwu8M2IthuVlZWjBPAMX83MfDXj61JVVV
'@thumb+ WA39npkLzDB2UjTfO+TTrE4Q6HA7W1tTcJIEPhWyr9MVpXVzdWVFTk4G3RSjk5OS/RIq9R1mhZWVknNT3N7Y+Tn5VO3dU00iZyBpmznlIURfkHBFA4S8ZSHDwAAAAASUVORK5CYII=
