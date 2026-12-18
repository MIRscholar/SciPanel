Option Explicit

' ============================================================
'  SciPanel - 箭头 / 圆角标注框
' ============================================================

Private Sub SFCallout_Bounds(ByVal sh As Shape, ByRef l As Single, ByRef t As Single, ByRef r As Single, ByRef b As Single)
    Dim cx As Single, cy As Single, hw As Single, hh As Single
    Dim rad As Double, dx As Double, dy As Double
    cx = sh.Left + sh.Width / 2
    cy = sh.Top + sh.Height / 2
    hw = sh.Width / 2
    hh = sh.Height / 2
    If Abs(sh.Rotation) < 0.01 Then
        l = sh.Left: t = sh.Top: r = sh.Left + sh.Width: b = sh.Top + sh.Height
        Exit Sub
    End If
    rad = sh.Rotation * 3.14159265358979 / 180#
    dx = Abs(hw * Cos(rad)) + Abs(hh * Sin(rad))
    dy = Abs(hw * Sin(rad)) + Abs(hh * Cos(rad))
    l = cx - dx: t = cy - dy: r = cx + dx: b = cy + dy
End Sub

Public Function SFCallout_Apply(ByVal styleKey As String, ByVal txt As String, ByVal dirKey As String, ByVal colorName As String, ByVal fontSize As Single, ByVal offset As Single, ByVal lineW As Single) As Long
    Dim sr As ShapeRange, sld As Slide, p As Presentation
    Dim i As Long, n As Long
    Dim l As Single, t As Single, r As Single, b As Single
    Dim l1 As Single, t1 As Single, r1 As Single, b1 As Single
    Dim cx As Single, cy As Single
    Dim col As Long, fs As Single, arrowLen As Single
    Dim tw As Single, th As Single, bw As Single, bh As Single
    Dim placeGap As Single
    Dim boxL As Single, boxT As Single, boxR As Single, boxB As Single
    Dim slideW As Single, slideH As Single
    Dim tb As Shape, box As Shape, ln As Shape, grp As Shape, lastSh As Shape
    Dim names() As Variant
    Dim k As Long
    Dim boxMidX As Single, boxMidY As Single
    Dim sx As Single, sy As Single, ex As Single, ey As Single
    Dim doBox As Boolean, doArrow As Boolean

    Set sr = SFSelectionShapes()
    If sr Is Nothing Or sr.Count = 0 Then
        SFMsg "请先选中要标注或指向的对象（图片、形状、文本框或组合）。"
        Exit Function
    End If
    Set sld = SFActiveSlide()
    If sld Is Nothing Then Exit Function
    Set p = Application.ActivePresentation
    slideW = p.PageSetup.SlideWidth
    slideH = p.PageSetup.SlideHeight

    txt = Trim$(txt)
    If fontSize <= 0 Then fs = 12 Else fs = fontSize
    If lineW <= 0.25 Then lineW = 1.5
    If offset < 0 Then offset = 0
    arrowLen = 28
    If Len(colorName) = 0 Then colorName = "黑色"
    col = SFColorFromName(colorName)
    If colorName = "白色" Then col = RGB(255, 255, 255)
    If colorName = "黄色" Then col = RGB(230, 180, 0)
    Select Case LCase$(styleKey)
        Case "arrow"
            doArrow = True
            doBox = False
        Case "both"
            doArrow = True
            doBox = True
        Case Else
            doArrow = False
            doBox = True
    End Select
    If doBox And Len(txt) = 0 Then txt = "标注"
    If Not doBox Then txt = ""

    SFCallout_Bounds sr(1), l, t, r, b
    For i = 2 To sr.Count
        SFCallout_Bounds sr(i), l1, t1, r1, b1
        If l1 < l Then l = l1
        If t1 < t Then t = t1
        If r1 > r Then r = r1
        If b1 > b Then b = b1
    Next i
    cx = (l + r) / 2
    cy = (t + b) / 2

    k = 0
    Set lastSh = Nothing
    If doBox Then
        Set tb = SFMeasureText(sld, txt, "Arial", fs, False)
        tw = tb.Width: th = tb.Height
        tb.Delete
        bw = tw + fs * 1.4
        bh = th + fs * 0.9
        If bw < fs * 3 Then bw = fs * 3
        If bh < fs * 2 Then bh = fs * 2
        If doArrow Then placeGap = offset + arrowLen Else placeGap = offset
        Select Case LCase$(dirKey)
            Case "left"
                boxL = l - placeGap - bw
                boxT = cy - bh / 2
            Case "top"
                boxL = cx - bw / 2
                boxT = t - placeGap - bh
            Case "bottom"
                boxL = cx - bw / 2
                boxT = b + placeGap
            Case Else
                boxL = r + placeGap
                boxT = cy - bh / 2
        End Select
        If boxL < 4 Then boxL = 4
        If boxT < 4 Then boxT = 4
        If boxL + bw > slideW - 4 Then boxL = slideW - 4 - bw
        If boxT + bh > slideH - 4 Then boxT = slideH - 4 - bh
        If boxL < 0 Then boxL = 0
        If boxT < 0 Then boxT = 0
        boxR = boxL + bw: boxB = boxT + bh
        boxMidX = boxL + bw / 2: boxMidY = boxT + bh / 2

        Set box = sld.Shapes.AddShape(msoShapeRoundedRectangle, boxL, boxT, bw, bh)
        On Error Resume Next
        box.Adjustments.Item(1) = 0.22
        On Error GoTo 0
        If colorName = "白色" Then
            box.Fill.Visible = msoFalse
        Else
            box.Fill.Visible = msoTrue
            box.Fill.Solid
            box.Fill.ForeColor.RGB = RGB(255, 255, 255)
            box.Fill.Transparency = 0
        End If
        box.Line.Visible = msoTrue
        box.Line.ForeColor.RGB = col
        box.Line.Weight = lineW
        With box.TextFrame2
            .WordWrap = msoFalse
            .AutoSize = 0
            .MarginLeft = 0
            .MarginRight = 0
            .MarginTop = 0
            .MarginBottom = 0
            .VerticalAnchor = msoAnchorMiddle
            .TextRange.Text = txt
            .TextRange.ParagraphFormat.Alignment = msoAlignCenter
            With .TextRange.Font
                .Name = "Arial"
                .Size = fs
                .Bold = msoFalse
                .Fill.ForeColor.RGB = col
            End With
        End With
        box.Name = "SciFig_CalloutBox_" & CStr(box.Id)
        k = k + 1
        ReDim Preserve names(1 To k)
        names(k) = box.Name
        Set lastSh = box
    End If

    If doArrow Then
        Select Case LCase$(dirKey)
            Case "left"
                ex = l - offset
                ey = cy
                If doBox Then
                    sx = boxR: sy = boxMidY
                Else
                    sx = ex - arrowLen: sy = cy
                End If
            Case "top"
                ex = cx
                ey = t - offset
                If doBox Then
                    sx = boxMidX: sy = boxB
                Else
                    sx = cx: sy = ey - arrowLen
                End If
            Case "bottom"
                ex = cx
                ey = b + offset
                If doBox Then
                    sx = boxMidX: sy = boxT
                Else
                    sx = cx: sy = ey + arrowLen
                End If
            Case Else
                ex = r + offset
                ey = cy
                If doBox Then
                    sx = boxL: sy = boxMidY
                Else
                    sx = ex + arrowLen: sy = cy
                End If
        End Select
        Set ln = sld.Shapes.AddLine(sx, sy, ex, ey)
        ln.Line.ForeColor.RGB = col
        ln.Line.Weight = lineW
        On Error Resume Next
        ln.Line.EndArrowheadStyle = msoArrowheadTriangle
        ln.Line.EndArrowheadLength = msoArrowheadLengthMedium
        ln.Line.EndArrowheadWidth = msoArrowheadWidthMedium
        On Error GoTo 0
        ln.Name = "SciFig_CalloutArrow_" & CStr(ln.Id)
        k = k + 1
        ReDim Preserve names(1 To k)
        names(k) = ln.Name
        Set lastSh = ln
    End If

    If k = 0 Then Exit Function
    On Error Resume Next
    If k > 1 Then
        Set grp = sld.Shapes.Range(names).Group
        If Not grp Is Nothing Then
            grp.Name = "SciFig_Callout_" & CStr(grp.Id)
            SFSetTag grp, SF_KIND, "Callout"
            SFSetTag grp, "SciFig_CalloutStyle", styleKey
            grp.Select
        End If
    Else
        Set lastSh = sld.Shapes(names(1))
        If Not lastSh Is Nothing Then
            lastSh.Name = "SciFig_Callout_" & CStr(lastSh.Id)
            SFSetTag lastSh, SF_KIND, "Callout"
            SFSetTag lastSh, "SciFig_CalloutStyle", styleKey
            lastSh.Select
        End If
    End If
    On Error GoTo 0
    SFCallout_Apply = k
End Function
