'@id shake-animation
'@name Shake Animation
'@desc Creates an After Effects-style wiggle animation effect on the selected shape.
'@author Xiaowan Briefing
'@icon mso:AnimationPreviewMenu

Option Explicit
Option Base 0

Sub bt_AnimaWiggle()
    On Error GoTo hexit
    Dim oShp As shape
    If ActiveWindow.Selection.Type = ppSelectionShapes Then
    Else
        MsgBox "Please select a shape first.", vbExclamation
    End If
    
    For Each oShp In ActiveWindow.Selection.ShapeRange
        With oShp
            Call AddCircularMotion(oShp, 0.25, True, 3, 1) ' 以图形中心为圆心，半径 3cm，3 秒完成 顺时针转 3 圈，
        End With
    Next
    Exit Sub
hexit:     WriteLog "bt_AnimaWiggle", Err.Number, Err.Description
End Sub

Sub AddCircularMotion(shp As shape, _
                      Optional radius_cm As Double = 1, _
                      Optional clockwise As Boolean = True, _
                      Optional duration As Single = 2, _
                      Optional circleCount As Integer = 1, _
                      Optional autoReverse As Boolean = False)

    On Error GoTo hexit
    Dim sld As slide
    Set sld = ActivePresentation.Slides(shp.Parent.slideIndex)

    ' 单位换算：cm → pt → 相对比例
    Dim r_pt As Double: r_pt = radius_cm * 28.35
    Dim slideW As Double: slideW = ActivePresentation.PageSetup.slideWidth
    Dim slideH As Double: slideH = ActivePresentation.PageSetup.slideHeight
    Dim relX As Double: relX = r_pt / slideW
    Dim relY As Double: relY = r_pt / slideH

    ' 初始化路径字符串
    Dim pathStr As String: pathStr = "M 0 0 "



    ' ? 起始段：从中心渐进过渡到圆周（模拟螺旋进入）
    Dim warmUpStep As Integer: warmUpStep = 10
    Dim i As Integer, c As Integer, deg As Double, x As Double, y As Double
    For i = 1 To warmUpStep
        deg = i * (90 / warmUpStep) ' 0~90度过渡
        If Not clockwise Then deg = -deg
        Dim scale1 As Double: scale1 = i / warmUpStep
        x = Round(relX * scale1 * Cos(deg * 3.1415926 / 180), 4)
        y = Round(relY * scale1 * Sin(deg * 3.1415926 / 180), 4)
        pathStr = pathStr & "L " & x & " " & y & " "
    Next
    
    ' ↓ 初始圆角度
    Dim startDeg As Double
    startDeg = 90   ' 螺旋最后一段角度（与 warmUpStep 一致
    Dim stepCount As Integer: stepCount = 72 ' 每圈分段数
    Dim stepAngle As Double: stepAngle = 360 / stepCount
    
    For c = 1 To circleCount
        For i = 0 To stepCount
            deg = startDeg + i * stepAngle
            If Not clockwise Then deg = -deg
            x = Round(relX * Cos(deg * 3.1415926 / 180), 4)
            y = Round(relY * Sin(deg * 3.1415926 / 180), 4)
            pathStr = pathStr & "L " & x & " " & y & " "
        Next
        startDeg = startDeg + 360
    Next

    ' 插入动画
    Dim eff As Effect
    Set eff = sld.TimeLine.MainSequence.AddEffect(shp, msoAnimEffectCustomMotionPath, , msoAnimTriggerWithPrevious)

    Dim bhv As AnimationBehavior
    Set bhv = eff.Behaviors.add(msoAnimTypeMotion)
    bhv.MotionEffect.path = pathStr

    ' 设置时间参数，匀速无加减速
    With eff.Timing
        .duration = duration
        .RepeatCount = 1
        .autoReverse = autoReverse
        .Accelerate = 0
        .Decelerate = 0
    End With
    Exit Sub
hexit:     WriteLog "AddCircularMotion", Err.Number, Err.Description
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

'@thumb data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAATCSURBVFhH7ZZ/TFtVFMfrNC
'@thumb+ b+Y+Ki0yUbib/3nxnqn4VsrW2hLaWwueg0uk1NlilDK0hfgZaug1YGJcNtiVNGKXWUAi22UMqPrQM2KDD52UqUDNwC22BTnNHNoDme+7hAhZYxHP3LT/JN++6975zz7j3nvMf5n/9CzP5jW/gpps30MvLEMY4Tok
'@thumb+ wHQy8jy1aJ+hGxpu6qONvZTocii0Bp5csNrSDNabi97eBXL9DhyBGf5SxOOnIBklFCpiqDDkeGre/rHxVrXJcT885C0uetIFY7O+hUZBCkWWRyvRekhzyQoGvE36YZQbrlVTq99oiyakuT8s+DVNvAihxDnMpuoN
'@thumb+ Nry0vJyscx+ycTc8/MByDXnwOsBj+Hy32QLls7RIxtD5v9Ws98AAl4FLLcFuClmhJwyTqqe0AuXydIs+6Jy7RbhUz1KcFnFRZsMDax1l0r0dS7US1iTX0bPvkFaY57MkHXPO98TrLDzSDJcV/Htd24zidW153He7
'@thumb+ z4v0mSU18v1rhr47JqHSJltXu7omwX9bwAL6PqaYmmzrWruB92GrshKb8dM5yoDeQGolZWxJFU614SABmTHW5hj0NuIJpdT+4ner3oIuwo7IL4bNdxXkbNeup2KRhhKj7hbeJ0qZPViU3YQ43X0HYydbM8PIU5Fs
'@thumb+ 94mGQ3KbVQRlciUqLJRzowRxrbYvaf3ELNr4ztKUUb8PyqSPThtz28SJOS5XkhTuMu5HCAWl0FQpVDJdU1zbBll3P3INhkzPUCP8sz8vK7RQfQxGOoJ1APEXurQpheIcBuN05KLZTTOcnwqV/LbphKzvzGbap01Q
'@thumb+ wP9Z4N+P3TQ0NDv/b09FysqanR83i856nZeyM+2/l9Imm/IRwTkS3nqVxjTKG56sroD6MQBr/fP2U0Gt+mZlcGP80SI8Pax2QK6ZxsOz+rYZIpKKu89fP134ijgSuXwObzwszff7GOg5mYmICCgoI3qPm7I1TZ1U
'@thumb+ n5WBGLHJMsJxLrzoCcMbvGx0Z+oj6gcyQAe7/Uw/EmO0zdmqajCwwODk4JBIJN1MWyPEC+euT42g12Pvc2lGFybmOcN0ornXZqm6X70jB8ZCqCD1Hq6hIYxB1ZjNls1lIf4Yn94OiL2GLvJLClSPr+bG2j8xEh44
'@thumb+ jnK207Yz+2VPT29vZRuyxzAaSfPgGp5qPwSXkxeAa66OwsXQh1Ex6B0vYeacnEOUlCub4VJBp3GTfV/BRdwtm48ZlN/kCAPfs5ggMg+tRyDA6cKoSvvXXwx5932DVYHTepifDg9leQjkgk0TZcEzL2d+hUMBtIqb
'@thumb+ FWKYsDUJAASo1QEhTAwMDADXp/aF55K3c9bv/NHcYufNN5vo1JKXmOTi3mYazz71irlOAADuIRKCxfQNNgN52dxefzLf8pJ1Jad0t1zTMilV1Bh8Jis9kM1C4LCYAkIHlqnaMMAuNjdGYBk8mUSW8PjSCt4k2e4n
'@thumb+ QsvVwWqVT6bCAQ+IXaho4f/bDvpAFKztXB9O//Sg+Wvr6+cS6XO59H9wVsLrtJkyEMX70Mnn4f+38xo6OjMzqdjnw93X9IENhkZqMIQX9//1heXl4iXb42REdHb7ZarWpMsk5SaqTrdXZ2tpeXl6uioqKepMsQDu
'@thumb+ cfR6qwSNZt5tcAAAAASUVORK5CYII=
