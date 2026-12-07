'@id batch-subtract-shapes
'@name Batch Subtract Shapes
'@desc Xiaowan Presentation - Batch subtract shapes.
'@author Xiaowan Briefing
'@icon squares-subtract

Option Explicit
Option Base 0

Sub bt_ShapesSubtract()
    On Error GoTo hexit
    bt_CombineShapes "ShapesSubtract"
    Exit Sub
hexit: WriteLog "bt_ShapesSubtract", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAGAAAABgCAYAAADimHc4AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAnFSURBVHhe7Z0NiFTXFYDvuf
'@thumb+ PWrkWILUY3ZGfGBokzW0sj1NbdVcZS09qS0hQSItTQhhiolFJDG0RCMNKWCA00ghIhigQLtmRBIYEIEeI2O7tSEkjpdncMQtyZaU2MgW0Qd8nMvtNz3hyX/Zl5P5uZ+2Zm3wc699yZ2XnvnPt/zz0PlAfJZKYTOz
'@thumb+ 9/SGnoR1SbFMAGeWsxiKsBYLVIpimiUmVJL2QaUOVQ4SiAHsyvjV1Sg4O1PmuUmgZwFP/l0iFK7qWPranktg1srFP6tnVkYmJwWvJCoaoBulO9mzTos5TcVMlpT8gI1xBgX3Fs6IJkGScmr7PE032/1Ar+Rk1Nt2
'@thumb+ S1LVT6VgPi7rvuTkz972ZhWLKNMs8AiXTfC6DgCCl/hWS1P9Qp0P/fJyPMkBH+Xsk0x2wT1N2zbZdGfFPE5QdimQrf9olc9rLkGMExQLIn04VY+heJ7dbZBoL7hGmwvvHJ2OAtyWo4XP3I+KUDy135DJXG9Svt8i
'@thumb+ 9ENAKoTMZK3Chd928AvIkKjJWQekCKtejF16CC5jrvF3LZzSI2HOhO9z6slT4nshujtrKfK46PnBe5pUim+rdSE3OGrFF7IimgjVsKV4bfFbGhaFD6Z5KuDaqrU2D1tqryGe5c4UvWFkoWKzkugHpMUg1HU53bKe
'@thumb+ magMZHTXZMjWLin4OTCmGfiDUBUN+SZMPRXms3PDKYGBt+X8SWJ58bekOSTYEzCooIj8gAIRMZIGQiA4RMZICQiQwQMsvSAIj4kSRDZ3nWAIBQtyHnEjVBIRMZIGQiA4RMZICQiQwQMpBI96Okq8KroYXx7NdEbC
'@thumb+ jJjd9Zb6vYDtDqm/TDKQWqU95aDEI3grPTFRhA7KaRkMt38VJ+fPi7Irhyd09mVSeW9gCqn9DfnCR93aJr/zcq+2IxNzIqH6tJUxggkdr2kFL2r+gGdklWyPgzADsz2Fh+GxQVlqrgJVvhUbeNrFCbIPbAi6f63q
'@thumb+ Ii+XrzKN/B1/6HjaVztZXPwA7e7o2n+8fjPf3bJHMeoRkgubGfLg5GAMBzR840AOpVSdaEFQoKtoroimMkxLcSG3sfkaxZQjEAO4EhIJV8WCVZzQOq8752AGfQc3N/LmSsTrrfs+z6KVkOxg1w74Zvd2u0z9DFLK
'@thumb+ kDbTBF0JbnnjEDCoPvkdM9kyFentscmTVAJmPFLOssXUnTOYHxAh3M2A9OjA36WqiD6RVv0LduihgMVK+wLjhp1ACJG6XdVAqqdkZhQsq/qHXH5okPRnKS5QmfK6ARzlOoMPDCHvcJ8Y/Lv3PSJoehiVTfm2SAho
'@thumb+ x2SImT9LcnRfSExu18QmaUXo9OXMlequQGJ3l/bwpj+hD9/g4aUHRJtidsOH274yvGDMBtPzU/H3q2/Yi3UMFzeso6EfbplaA4xtB6JxXxAyT6cIWEB401QdrqeMSP8m1tby7ksi+1mvIZbsLyueyxKbDSJHrOgm
'@thumb+ km8T1jBqBRww8k6QIcLI5dvipCy1LxIoSnRawJtS40FzKF27qOkF9nnZBky+OcxKQaLWINoMvsMNSLJjk6Whcq9zJUEWrTXAZoM2gwMSjJ6qCajAzQQOxy6S/O8LgGNGx9JjJAA/nP1X8UAatM1hDL1AEfzo8PXY
'@thumb+ wM0GDyV0YG9AxupprwB1L6SVY8zaA309zqeX7f2EQske57m35uh4hVyY9naZa+vIhqQMhEBgiZyAAhExkgZIwZgCYlvpdqlxMma4D7WpDnukl70jRNEAIsbXuvxYn6ABNwPI503554uv/5eKp//z33Z2b3xCMDNB
'@thumb+ jeJUt8XB6nSegZmmUeAlB/tmKlwh0focgADYT9Ru2YPqcWBAi54yNUcU6LaBidWHqhpusigIWAByIDNBBSvnvUSYBdkQFChsPVuI6/yYrrOdiRiBF1RtP42zNoKYJ6jX3hRYyoIxoQPF2xiW72hY9v7DMWyGi5IE
'@thumb+ H7yh9S2n+kXPZeCzhz9ToWVK+Nn2bCzyaUZvcJuvlTIvsDYBX3DUH+uSm/QvOEDzCJMwoqz1jHMOT4CTQ58e2Z3E44Brj+weBN6g0e5d16JzcEqKMPVgvbhNl5QGEsO0TNxEERjUK176Lz+8uQeROx/Hj2RUT1tM
'@thumb+ mawE2fXS4/IWJ7gZ7nFUYXzYTZNRw18BlZ7wCnXxBWvlbwU3Zgkqy2gu7vj26FGRUeX/QAB+azTwr51ffed1rN2J/Sp+6jHvKr8lb9QHVe644fT4y/07ad72efFv5715r4dUr+iJr3eYWdRp4DhbUdz9II0Rt5ts
'@thumb+ Bj9LX1krVkUMFVmv0db6dgsF4k0tt20p0/Sf+6SAF8tuzV4roVA23lDR4RERERERERERER4RtfE7F6w85KNsBWreCamrYut+Kp+KDwPSvQXaTx6bkPizNqAHlgHIermbtLVHTCxASIVNJKOPdsl06rOUFKUKkcaf
'@thumb+ 4pXgE2ZgD2EluJ5RFKLvKV4UU51Pb2dghTMI9MxorfKL1TNbQZx8VQ2LtoNbRRdNrlvfRS1VGJw7xo1E+K2DaQ8vdWVT7D27qgf2PMAF7BOhCbKmpiXSDlZyRZi53GDEBX43pAA0A9wDGFRGwLqK33dGgzZgAq4Z
'@thumb+ 6bLjHLaptawFGAHW8Qd6bN1QCl3pPXmiDAb9vFA8/W1p8k6cbiLclGQT/k+aBkKjEpGrK9xhF1Javl4AKUSPefpntZFKR1IYBq0Og8gEP4spJF9GKUHy1LV5ktz3QMOK4zQah4/O2n1NcrGR6gmgbbPhp0PpJMZj
'@thumb+ pnVn7OT6TNUAniiJC+Co8TtG9Fxz1mDZDq389HdET0Dc8T2G/Jr+tKsqfvARvhbABjO7BSqFT+Op8bPilZrnA7j9p6nZLBayyqE/lcdp/JPkAV1lnH6CYDP7Od5wmAeM5v/0Ad/itBlc84R4eUepmPDlVy3LHB+j
'@thumb+ 29LEH5WLaVfZyTRg3g+KGC/ThdwBLOBMMatMue7Sr1H7vpZele3Hx0SKufi1QTXtuh2rxHxEBwWM47zxYwawCistywNA88BOUZ8liDDhRUuzo+vD94YW0poDpfyGWPiGTeAAzH1qRJymGuipJVN9DGL+7kRR2ypO
'@thumb+ oL4oUpbT0ukkMoBmA4YhRotcVZGfQDGUvP2H8VqSY61nGBOm3fIYyrwX47kqzJ7Zj1Ll37NRHdoWvnAked+w8XPpk8NAMw7Jylb1sczutFz34B4LCfISJHP6cO+BkRA0OKGnCcpjxgRWpbPeFaiyuKH6DOffudEG
'@thumb+ ULMToMdcNZrrZLu6mDyvC6EF24PNwBP9I2HAwaYJuHomjDIbrDhyXLFfq9HCnjVH6t9VIQj7Xunq0bNMaepe87IycOCo6AVFDgPbtUOunu96rU/wHDraPZuVtkYwAAAABJRU5ErkJggg==
