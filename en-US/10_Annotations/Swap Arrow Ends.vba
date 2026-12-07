'@id swap-arrow-ends
'@name Swap Arrow Ends
'@desc Swaps the start and end arrowheads of the selected connector or line shapes.
'@author Xiaowan Briefing
'@icon mso:DiagramReverseClassic

Option Explicit
Option Base 0

Sub bt_ChangeArrow()
    On Error GoTo hexit
    Dim oSld As slide
    Dim oShp As shape
    Dim A_BeginArrowheadStyle As Double
    Dim A_BeginArrowheadLength As Double
    Dim B_EndArrowheadStyle As Double
    Dim B_EndArrowheadLength As Double
    
    If ActiveWindow.Selection.Type = ppSelectionNone Then Exit Sub
    If ActiveWindow.Selection.ShapeRange.count < 1 Then Exit Sub
    Set oSld = ActiveWindow.Selection.SlideRange(1)
    
    For Each oShp In ActiveWindow.Selection.ShapeRange
        If oShp.Type = 9 Or oShp.AutoShapeType = -2 Then
            With oShp
                A_BeginArrowheadStyle = .line.BeginArrowheadStyle
                A_BeginArrowheadLength = .line.BeginArrowheadLength
                B_EndArrowheadStyle = .line.EndArrowheadStyle
                B_EndArrowheadLength = .line.EndArrowheadLength
                .line.BeginArrowheadStyle = B_EndArrowheadStyle
                .line.BeginArrowheadLength = B_EndArrowheadLength
                .line.EndArrowheadStyle = A_BeginArrowheadStyle
                .line.EndArrowheadLength = A_BeginArrowheadLength
            End With
        End If
    Next
    Exit Sub
hexit:     WriteLog "bt_ChangeArrow", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAANvSURBVFhHYxgFo4AAYLJM6H
'@thumb+ GzTu7zsU6ZGGoYWCABFacP8KzZNCOw89D/0Amn/7uWLt+uH1wpApWiPfCs3Tg9qOfY/5C+k/89qtatkzBM5YRK0R541WyeFtR99H9Ax4G/ntXr50CFaQ8CA1cyedZumhrUdQRk+X+v2s33TKKaAq2Te1yskns9sW
'@thumb+ GblAneFrGtdkDtTGbRrTbWKRMCDMOrleTt4vhBaccqodNTRsaW3SiqSccubVKgaUS9McQ2LMCjev0kUJD7Ne/679u0479v4/a//q17/we078eJQ3qBUVS59jFQO6dbxerbUTOv/3fIm1OnH1ZpFdxzHGyWpFmAtF
'@thumb+ vp0kUxs2//dyleuhdiGxbgUbU+P6Bt33//tr1gB/g0bv/hXbf5GxD/xYX9W/b8B1p8Haidw7Vs5fmQ/pP/7fNmlxsFlpmDLAdG4R8ZixAp1+LFM0Mnnv3vXLRoM8Q2HMCrdlMmyNdBXYf/e9dvvm8YXesEClJg8G
'@thumb+ piw6ZxHVqGIRXKIL0gdRYJ7TrGPoXCUubBHCYx9dpm0fWaDLa2zIbRVRLmyV26RqHlsmCL8AGv2g25oJAIBiZEz7pNexU9onihUvQDHlUb80FxHAYMNq/ajWeME3pkoFL0A8BEWQxMC98DOw7+dytfcZyo4KM2MA
'@thumb+ 2vVwXFs2XqBBMT/wohqPDgBaCEaJs2KQxUBlgmddtChekHTBLbFd0rV18MnXDmv1/rnv8eNevLoFL0A4bRLRLAhHsCVImBErJHzYYCqBQdgYwMu1fdxu2g8gSUpT2qN+ZAZXAD07hmW0JluVF0vaGcnBybRXyXu2
'@thumb+ VSnxe2+gGELRO6Ha2Se5KBpenbwM6D/0GFm1f1+jSoVVgBo3vFygeEynLXkiWbhTQMJXwatgJLS2ClhVQvoGM/YDENqk9AxTqoeAeJuVesTofahwEYXcuWXyFUlgPplcKaJuKeNeu/Ag3/j61+gOP6LV99Grf9gj
'@thumb+ sAWJ44l6zAHRXElOU6AWXSDAxAfniNhmlckxa2+gGEdUOKFcwT2sJ8G3cAo+AQMAr2/HetWJUJtYr2wCCqWc67YesFUH0Cigq3yjUZUCnaA/uMadreDdvuguoRkOX44p3qABT8HpVrrge0H/jv3bj9i3sVHS0HAZ
'@thumb+ PQenGrtD5jcDsBmKagwqNgFOAADAwAdhsDSfzTu6oAAAAASUVORK5CYII=
