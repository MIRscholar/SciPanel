Option Explicit

' ============================================================
'  SciPanel - 显著性标注（比较括号 / 箭头 / 文字符号）
' ============================================================

Public Function SFSignif_Apply(ByVal txt As String, ByVal styleKey As String, ByVal posKey As String, ByVal offset As Single, ByVal fontSize As Single, ByVal colorName As String) As Long
    Dim sr As ShapeRange, i As Long
    Dim sld As Slide, sh As Shape, tb As Shape
    Dim minL As Single, minT As Single, maxR As Single, maxB As Single
    Dim x1 As Single, x2 As Single, mainY As Single, tickH As Single
    Dim colRGB As Long, fs As Single
    Dim ln As Shape, ln2 As Shape
    Dim names() As Variant, k As Long, grp As Shape
    Dim tw As Single, th As Single

    Set sr = SFSelectionShapes()
    If sr Is Nothing Then
        SFMsg "请先选中要添加显著性标注的对象（图片/文本框/组合等），再执行。"
        Exit Function
    End If
    Set sld = SFActiveSlide()
    If sld Is Nothing Then Exit Function
    txt = Trim$(txt)
    If Len(txt) = 0 Then txt = "*"
    If offset < 0 Then offset = 0
    colRGB = SFColorFromName(colorName)
    If colorName = "白色" Then colRGB = RGB(255, 255, 255)

    minL = sr(1).Left: minT = sr(1).Top
    maxR = sr(1).Left + sr(1).Width: maxB = sr(1).Top + sr(1).Height
    For i = 2 To sr.Count
        Set sh = sr(i)
        If sh.Left < minL Then minL = sh.Left
        If sh.Top < minT Then minT = sh.Top
        If sh.Left + sh.Width > maxR Then maxR = sh.Left + sh.Width
        If sh.Top + sh.Height > maxB Then maxB = sh.Top + sh.Height
    Next i
    If fontSize <= 0 Then
        fs = CSng(SFMax(10, SFMin(18, Round((maxR - minL) * 0.06))))
    Else
        fs = fontSize
    End If

    If styleKey = "text" Then
        Set tb = SFMeasureText(sld, txt, "Arial", fs, True)
        With tb.TextFrame
            .WordWrap = msoFalse
            .TextRange.Font.Color.RGB = colRGB
            .TextRange.Font.Name = "Arial"
            .TextRange.Font.Size = fs
            .TextRange.Font.Bold = msoTrue
        End With
        tw = tb.Width: th = tb.Height
        tb.Left = (minL + maxR) / 2 - tw / 2
        If tb.Left < 2 Then tb.Left = 2
        If posKey = "bottom" Then
            tb.Top = maxB + offset
        Else
            tb.Top = minT - offset - th
        End If
        If tb.Top < 2 Then tb.Top = 2
        tb.Name = "SciFig_Signif_" & CStr(tb.Id)
        SFSetTag tb, SF_KIND, "Signif"
        tb.Select
        SFSignif_Apply = 1
        Exit Function
    End If

    x1 = minL: x2 = maxR
    If x2 - x1 < 8 Then x2 = x1 + 8
    If posKey = "bottom" Then
        mainY = maxB + offset
    Else
        mainY = minT - offset
    End If
    tickH = 5
    ReDim names(1 To 4)
    k = 1
    ' 主横线
    Set ln = sld.Shapes.AddLine(x1, mainY, x2, mainY)
    ln.Line.ForeColor.RGB = colRGB
    ln.Line.Weight = 1.1
    ln.Name = "SciFig_SignifLine_" & CStr(ln.Id)
    names(k) = ln.Name: k = k + 1
    If styleKey = "arrow" Then
        On Error Resume Next
        ln.Line.EndArrowheadStyle = msoArrowheadTriangle
        ln.Line.EndArrowheadLength = msoArrowheadLengthMedium
        ln.Line.EndArrowheadWidth = msoArrowheadWidthMedium
        On Error GoTo 0
    Else
        ' 比较括号两端短竖线（朝向被标注对象）
        Dim dy As Single
        If posKey = "bottom" Then dy = -tickH Else dy = tickH
        Set ln = sld.Shapes.AddLine(x1, mainY, x1, mainY + dy)
        ln.Line.ForeColor.RGB = colRGB
        ln.Line.Weight = 1.1
        ln.Name = "SciFig_SignifLine_" & CStr(ln.Id)
        names(k) = ln.Name: k = k + 1
        Set ln2 = sld.Shapes.AddLine(x2, mainY, x2, mainY + dy)
        ln2.Line.ForeColor.RGB = colRGB
        ln2.Line.Weight = 1.1
        ln2.Name = "SciFig_SignifLine_" & CStr(ln2.Id)
        names(k) = ln2.Name: k = k + 1
    End If
    ' 标注文字
    Set tb = SFMeasureText(sld, txt, "Arial", fs, True)
    With tb.TextFrame
        .WordWrap = msoFalse
        .TextRange.Font.Color.RGB = colRGB
        .TextRange.Font.Name = "Arial"
        .TextRange.Font.Size = fs
        .TextRange.Font.Bold = msoTrue
    End With
    tw = tb.Width: th = tb.Height
    tb.Left = (x1 + x2) / 2 - tw / 2
    If tb.Left < 2 Then tb.Left = 2
    If posKey = "bottom" Then
        tb.Top = mainY + 2
    Else
        tb.Top = mainY - th - 1
    End If
    If tb.Top < 2 Then tb.Top = 2
    tb.Name = "SciFig_Signif_" & CStr(tb.Id)
    names(k) = tb.Name: k = k + 1

    ReDim Preserve names(1 To k - 1)
    On Error Resume Next
    Set grp = sld.Shapes.Range(names).Group
    If Not grp Is Nothing Then
        grp.Name = "SciFig_SignifGrp_" & CStr(grp.Id)
        SFSetTag grp, SF_KIND, "Signif"
        grp.Select
    Else
        tb.Select
    End If
    On Error GoTo 0
    SFSignif_Apply = 1
End Function
