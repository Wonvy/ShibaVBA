'@id add-shape-to-animated-group
'@name Add Shape to Animated Group
'@desc Add a selected shape into an existing animated group while preserving its animations.
'@author Xiaowan Briefing
'@icon mso:ObjectsRegroup

Option Explicit
Option Base 0

Sub bt_GroupAddShape()
    On Error GoTo hexit
    Dim oSld As slide
    Dim oShp As shape
    Dim oShp2 As shape
    Dim hasFlash As Boolean
    Dim oName As String
    Dim i As Integer
    
    Set oSld = ActiveWindow.Selection.SlideRange(1)
    Set oShp = ActiveWindow.Selection.ShapeRange(1)
    Set oShp2 = ActiveWindow.Selection.ShapeRange(2)
    
    If oShp.Type = msoGroup Then
        If hasAnimation(oSld, oShp) Then
            oShp.PickupAnimation
            hasFlash = True
        End If
        oName = oShp.name
        CommandBars.ExecuteMso ("ObjectsUngroup")
        oShp2.Select msoFalse
        CommandBars.ExecuteMso ("ObjectsGroup")
        
        With ActiveWindow.Selection.ShapeRange(1)
            .name = oName
            If hasFlash = True Then
                .ApplyAnimation
            End If
        End With
        
    End If
hexit:
End Sub

Function hasAnimation(oSld As slide, oShp As shape) As Boolean
    Dim oCount As Integer
    Dim i As Integer
    
    oCount = oSld.TimeLine.MainSequence.count
    If oCount <= 0 Then hasAnimation = False
    
    For i = 1 To oCount Step 1
        With oSld.TimeLine.MainSequence(i)
            If .shape.ID = oShp.ID Then
                hasAnimation = True
                Exit Function
            End If
        End With
    Next i
    hasAnimation = False
End Function

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAU1SURBVFhHzZdrTJNXGMeJyw
'@thumb+ bbh5ll02SOYOYSFYzCmEpAZI62XmhphSIoRqibXIpj0JJMSin0QkuBgaDWC3KpzssmaLZxacsU0YIgTlDnAptMt+lCYqdUpNBVytlz4Gh0VvtWNrdf8nzoed/+n/+5P6/b/wIul5vC5/OPQNQwGIz10PQihIcL8R
'@thumb+ LEzLi4uL0pKSlf8ni8Km9vby9oo0ZycvKxsrIyVFhYiKRS6UB+fn6nSqU6TzXg/XMKhaJHqVSikpISJBaLUXBwsD+Rd05SUtIxnDw9PR3pdDr0LJhMJiSTyZBEIkEikcg1A0wmM1Yul5tw8qtXrxJJ17Barai1tR
'@thumb+ VptVoUHx9/ZNasWW8QeWrAUHYSrUnR3t6OfH19OUSWMh54LonGpDAajXj41xJdyvxjBtra2tCSJUvWEV3KPNXA6OjosYvd3eLW5iZZR0uT5JzxhNhmtVTbbLYR8soD8AgEBQVFE13KPNXAPbt9p9vi1LemrxSlz4
'@thumb+ 5WVXnHFu6IkexP2Fe+i71Lo9kACzghNzd3I2zFD2NjYzeB3hys+VA4PSecToHpjvVwgqZVHibT340qPYeWZ39zfT6vNIqfEMeQSXPqIbkRTJzMy8trLigo6MB694PKOeEBL3WRXGhsbOwnCAPEFzaLed8vV344dO
'@thumb+ Na7+6fv+9cGJR6gM2U6q6tVp9CYVJdv7C8RTQ4aP5saGjITv7uEGfnxCv5KtUl258jvSP37IqjZ/rSimovCCUHzwtWCCsE00P4gnfChBl+a8QZ72/ek8mS6brZed8ijuokYsr0v2dUnxWCWQXELZLvMZydEx5bRO
'@thumb+ ItFY1d/Ig8Q1FoVv3ZVbmNFtxLbnEH4pacRVHj0QnRgTjKEyhcrh8PTn4LWpnT8GvqbiMLDOwl+Z7IE8+JUIF22XJJ/Wm2shlFFJxGLLn+9qrsr67QBPt66BkHeukZn/fShPt7VmTWXmbJ9LfC5QbEyTsO06C3s+
'@thumb+ W66q4rNz8CA90kzxNxeE6EJO55nSltrFsNiUHYEirYX700dTdjXoxoOjx+FWIqCQ//tZLFLFljBxl+O0xHRd+NgXhIfpHkeCoODQTzNetZct0wW3ncRhNo1dDkPvHkUcLE9V4suaFuNQw7U2YAs42VP16/vYFKz+
'@thumb+ /j2EDy9m2RRWcQrO7zPhyhJ2l+hJlxW6eGCA/tomfW3qFvOWpiSRsq+vrv4J4/2D1UcGhgafL2g9FlXYgl1deRpsfweTdkbjA7PiZwxZq1AXRuxOWePh4kv0B0KePYQNKOssiiNhiBhu9msze/SZofxl0iyW42D9
'@thumb+ zuH747+BsOZB8dIJou4dgAXxMNW2oI9rZt2SeVSk/PpX9fAy+r1epLRGNSODQQwxN6sqVf1+N9D7tgKExSV7ns44qwhRtL3p4blYPrQ3dnRzVVHBrALM/Q+jNzG9oiCk6hiAkjf3BUzX2BCaV8/PxfN4AJTNw2h/
'@thumb+ Hp4Z2wt/vCFU1oneYyCtpUthU/ey4G7hPIUy0M5BXwP0itUgcm7giFpinP1YADpuArlWhMClwxBQQERBJdakybNm0mvs/xlTo8PEykXAOqKmQ2m5HBYEB0Oj0NZF+YUKcAXJ/luJiAj5bxK/VZsFgsCH/8YB2BQH
'@thumb+ Bz0aJFPkTeOVBG1RQXF48XE/g+x8OI55JqYNNNTU3jyXFkZWXZYR1Q/3DBNRwkt0IpZYW6rgaKzki8kFyIKBqNlg49N4HOSFpamgnWwXwi7xw/Pz8vSPoeDvj52kSr6yxYsGAemPHHyWfMmIGL1f8aN7e/AEQxKl
'@thumb+ XZ4poxAAAAAElFTkSuQmCC
